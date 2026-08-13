import os
import datetime
import time
import threading
import tkinter as tk
from tkinter import messagebox, filedialog
import customtkinter as ctk
import win32com.client as win32
import pandas as pd
import pythoncom
import re
import unicodedata
import json
import shutil
import subprocess
import sys

# ============================================================
#  PROJETO: Automação Cashback (Portfólio)
#  Descrição: Processamento mensal de verbas, gerando relatórios
#             individuais em Excel e rascunhos de e-mail no Outlook.
# ============================================================

def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ================= CONFIGURAÇÕES GLOBAIS =================
DEFAULT_EMAIL_ADM = "admin@exemplo.com"
CONFIG_FILE = "config_cashback.json"

COLOR_GRAY_TOTAL = 12566463
COLOR_BORDER_GRAY = 12566463
COLOR_RED_TITLE = 192
COLOR_WHITE_TEXT = 16777215
COLOR_RED_TEXT = 255

# ================= UTILITÁRIOS =================
def fix_path(path):
    if not path: return ""
    return os.path.normpath(os.path.abspath(path))

def obter_caminhos_padrao():
    return "", ""

def carregar_config():
    padrao_work, padrao_csv = obter_caminhos_padrao()
    cfg = {
        "work_dir": padrao_work,
        "dir_csvs": padrao_csv,
        "email_adm": DEFAULT_EMAIL_ADM,
        "etapa1": True, "etapa2": True, "etapa3": True
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r') as f:
                carregado = json.load(f)
                if carregado.get("work_dir") and os.path.exists(carregado["work_dir"]):
                    cfg["work_dir"] = fix_path(carregado["work_dir"])
                if carregado.get("dir_csvs") and os.path.exists(carregado["dir_csvs"]):
                    cfg["dir_csvs"] = fix_path(carregado["dir_csvs"])
                if "email_adm" in carregado:
                    cfg["email_adm"] = carregado["email_adm"]
                for k in ["etapa1", "etapa2", "etapa3"]:
                    if k in carregado:
                        cfg[k] = bool(carregado[k])
        except: pass
    return cfg

def salvar_config(config):
    with open(CONFIG_FILE, 'w') as f: json.dump(config, f)

def normalizar_texto(texto):
    if not isinstance(texto, str): return str(texto)
    nfkd = unicodedata.normalize('NFKD', texto)
    sem_acento = u"".join([c for c in nfkd if not unicodedata.combining(c)])
    return " ".join(sem_acento.upper().split())

def limpar_nome_arquivo_seguro(texto):
    if not texto: return "SEM_NOME"
    nfkd = unicodedata.normalize('NFKD', str(texto))
    texto_sem_acento = u"".join([c for c in nfkd if not unicodedata.combining(c)])
    texto_limpo = re.sub(r'[^A-Za-z0-9 \-_]', '', texto_sem_acento)
    return " ".join(texto_limpo.split())

def obter_infos_data():
    hoje = datetime.date.today()
    primeiro_dia_atual = hoje.replace(day=1)
    ultimo_dia_mes_anterior = primeiro_dia_atual - datetime.timedelta(days=1)
    meses_pt = {1:"janeiro", 2:"fevereiro", 3:"março", 4:"abril", 5:"maio", 6:"junho",
                7:"julho", 8:"agosto", 9:"setembro", 10:"outubro", 11:"novembro", 12:"dezembro"}
    return {
        "dd_mm_yyyy": ultimo_dia_mes_anterior.strftime("%d.%m.%Y"),
        "mes_extenso": meses_pt[ultimo_dia_mes_anterior.month],
        "ano": str(ultimo_dia_mes_anterior.year),
        "nome_pasta": f"{meses_pt[ultimo_dia_mes_anterior.month].capitalize()} {ultimo_dia_mes_anterior.year}",
        "mes_anterior_cap": meses_pt[ultimo_dia_mes_anterior.month].capitalize()
    }

def encontrar_arquivo_por_termo(diretorio, termo, ignorar_termo=None):
    if not os.path.exists(diretorio): return None
    for f in os.listdir(diretorio):
        nome_lower = f.lower()
        if termo.lower() in nome_lower and not f.startswith("~$") and not f.endswith(".tmp"):
            if ignorar_termo and ignorar_termo.lower() in nome_lower: continue
            return fix_path(os.path.join(diretorio, f))
    return None

def obter_planilha(wb, nome_parcial):
    nome_lower = nome_parcial.lower()
    try:
        count = wb.Sheets.Count
        for i in range(1, count + 1):
            ws = wb.Sheets(i)
            if ws.Name.lower().strip() == nome_lower: return ws
        for i in range(1, count + 1):
            ws = wb.Sheets(i)
            if nome_lower in ws.Name.lower(): return ws
    except Exception as e:
        raise Exception(f"Erro Excel na aba '{nome_parcial}': {e}")
    raise Exception(f"Aba '{nome_parcial}' não encontrada.")

# ================= DIÁLOGO: ERROS =================
class DialogoErroScroll(ctk.CTkToplevel):
    def __init__(self, parent, lista_erros):
        super().__init__(parent)
        self.title("Relatório de Falhas")
        self.geometry("500x450")
        self.resultado = False
        self.attributes("-topmost", True)

        x = parent.winfo_x() + (parent.winfo_width() // 2) - 275
        y = parent.winfo_y() + (parent.winfo_height() // 2) - 225
        self.geometry(f"+{x}+{y}")

        lbl = ctk.CTkLabel(self, text=f"Ocorreram falhas em {len(lista_erros)} processos.",
                          font=ctk.CTkFont(size=14, weight="bold"), text_color="#FFA500")
        lbl.pack(pady=(20, 5))

        lbl_sub = ctk.CTkLabel(self,
            text="Deseja realizar a limpeza automática e tentar novamente APENAS estes itens?",
            text_color="gray", wraplength=500)
        lbl_sub.pack(pady=(0, 10))

        self.scroll_frame = ctk.CTkScrollableFrame(self, width=500, height=250, fg_color="#2B2B2B")
        self.scroll_frame.pack(pady=10, padx=20)

        for item in lista_erros:
            lbl_erro = ctk.CTkLabel(self.scroll_frame, text=f"• {item}", anchor="w",
                                   justify="left", font=("Consolas", 11))
            lbl_erro.pack(fill="x", pady=2)

        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(pady=20)

        self.btn_retry = ctk.CTkButton(btn_frame, text="Tentar Novamente", width=160,
                                       fg_color="#2E7D32", hover_color="#1B5E20",
                                       command=self.on_sim)
        self.btn_retry.pack(side="left", padx=10)

        self.btn_cancel = ctk.CTkButton(btn_frame, text="Finalizar", width=120,
                                        fg_color="gray", hover_color="#555555",
                                        command=self.on_nao)
        self.btn_cancel.pack(side="left", padx=10)

        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self.on_nao)
        self.wait_window()

    def on_sim(self):
        self.resultado = True
        self.destroy()
    def on_nao(self):
        self.resultado = False
        self.destroy()

# ================= DIÁLOGO: CONFIGURAÇÕES =================
class DialogoConfig(ctk.CTkToplevel):
    def __init__(self, parent, config_inicial):
        super().__init__(parent)
        self.title("Configurações")
        self.geometry("350x330")
        self.config_temp = config_inicial.copy()
        self.salvou = False
        self.attributes("-topmost", True)

        x = parent.winfo_x() + 50
        y = parent.winfo_y() + 50
        self.geometry(f"+{x}+{y}")

        # --- E-mail ---
        lbl_email = ctk.CTkLabel(self, text="E-mail Remetente",
                                font=ctk.CTkFont(size=13, weight="bold"))
        lbl_email.pack(anchor="w", padx=20, pady=(20, 5))
        self.ent_email = ctk.CTkEntry(self, height=28, font=ctk.CTkFont(size=11))
        self.ent_email.pack(fill="x", padx=20, pady=(0, 12))
        self.ent_email.insert(0, self.config_temp.get("email_adm", DEFAULT_EMAIL_ADM))

        # --- Separador ---
        sep = ctk.CTkFrame(self, height=1, fg_color="#444444")
        sep.pack(fill="x", padx=20, pady=(5, 15))

        # --- Etapas ---
        lbl_etapas = ctk.CTkLabel(self, text="Etapas de Processamento",
                                 font=ctk.CTkFont(size=13, weight="bold"))
        lbl_etapas.pack(anchor="w", padx=20, pady=(0, 10))

        frame_checks = ctk.CTkFrame(self, fg_color="transparent")
        frame_checks.pack(fill="x", padx=40)

        self.chk1 = ctk.CTkCheckBox(frame_checks,
                                   text="Parte 1 - Atualizar Base de Faturamento",
                                   font=ctk.CTkFont(size=13))
        self.chk1.pack(anchor="w", pady=4)
        if self.config_temp.get("etapa1", True): self.chk1.select()

        self.chk2 = ctk.CTkCheckBox(frame_checks,
                                   text="Parte 2 - Atualizar Base de Devolução",
                                   font=ctk.CTkFont(size=13))
        self.chk2.pack(anchor="w", pady=4)
        if self.config_temp.get("etapa2", True): self.chk2.select()

        self.chk3 = ctk.CTkCheckBox(frame_checks,
                                   text="Parte 3 - Gerar Relatórios e E-mails",
                                   font=ctk.CTkFont(size=13))
        self.chk3.pack(anchor="w", pady=4)
        if self.config_temp.get("etapa3", True): self.chk3.select()

        # --- Botão salvar ---
        btn_salvar = ctk.CTkButton(self, text="Salvar Configurações", height=30, width=180,
                                   fg_color="#2E7D32", hover_color="#1B5E20",
                                   font=ctk.CTkFont(weight="bold"),
                                   command=self.salvar)
        btn_salvar.pack(pady=25)

        self.transient(parent)
        self.grab_set()

    def salvar(self):
        self.config_temp["email_adm"] = self.ent_email.get().strip()
        self.config_temp["etapa1"] = bool(self.chk1.get())
        self.config_temp["etapa2"] = bool(self.chk2.get())
        self.config_temp["etapa3"] = bool(self.chk3.get())
        self.salvou = True
        self.destroy()

# ================= CLASSE PRINCIPAL =================
class AutomacaoCashback:
    def __init__(self, root):
        self.root = root
        self.root.title("Automação Cashback")
        self.root.geometry("520x580")
        self.root.minsize(560, 560)
        try:
            icone_path = resource_path(os.path.join("assets", "logo.ico"))
            self.root.iconbitmap(default=icone_path)
        except Exception as e:
            print(f"Erro ao carregar ícone: {e}")

        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        self.config = carregar_config()
        self.running = False
        self.paused = False
        self.stop_event = False
        self.log_file = None

        self.caminho_work = self.config.get("work_dir", "")
        self.caminho_csv = self.config.get("dir_csvs", "")

        self._setup_ui()

    def _setup_ui(self):
        self.root.grid_columnconfigure(0, weight=1)

        # ===== HEADER =====
        frame_header = ctk.CTkFrame(self.root, corner_radius=0, fg_color="transparent")
        frame_header.grid(row=0, column=0, sticky="ew", padx=20, pady=(15, 8))

        lbl_title = ctk.CTkLabel(frame_header, text="Automação Cashback",
                                 font=ctk.CTkFont(size=16, weight="bold"))
        lbl_title.pack(side="left")

        lbl_sub = ctk.CTkLabel(frame_header, text="v1.0", text_color="gray",
                               font=ctk.CTkFont(size=11))
        lbl_sub.pack(side="left", padx=10, pady=(4, 0))

        btn_config = ctk.CTkButton(frame_header, text="Configurações", width=110, height=28,
                                   font=ctk.CTkFont(size=13),
                                   fg_color="#555555", hover_color="#333333",
                                   command=self.abrir_configuracoes)
        btn_config.pack(side="right")

        # ===== SEÇÃO: DIRETÓRIOS =====
        frame_dir = ctk.CTkFrame(self.root)
        frame_dir.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 8))
        frame_dir.grid_columnconfigure(0, weight=1)

        lbl_dir_title = ctk.CTkLabel(frame_dir, text="Diretórios de Trabalho",
                                     font=ctk.CTkFont(size=13, weight="bold"))
        lbl_dir_title.grid(row=0, column=0, sticky="w", padx=12, pady=(10, 6))

        # --- Pasta Base ---
        lbl_pasta = ctk.CTkLabel(frame_dir, text="Pasta do Arquivo Base (verbas):",
                                 text_color="#BBBBBB", font=ctk.CTkFont(size=13))
        lbl_pasta.grid(row=1, column=0, sticky="w", padx=12, pady=(0, 2))

        frame_pasta1 = ctk.CTkFrame(frame_dir, fg_color="transparent")
        frame_pasta1.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 8))
        frame_pasta1.grid_columnconfigure(0, weight=1)

        self.entry_work = ctk.CTkEntry(frame_pasta1, height=28, font=ctk.CTkFont(size=12),
                                       placeholder_text="Pasta que contém base_template.xlsx...")
        self.entry_work.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        if self.caminho_work:
            self.entry_work.insert(0, self.caminho_work)

        btn_work = ctk.CTkButton(frame_pasta1, text="Selecionar", width=85, height=28,
                                 font=ctk.CTkFont(size=12),
                                 command=self.selecionar_pasta_work)
        btn_work.grid(row=0, column=1)

        # --- Pasta CSVs ---
        lbl_csv = ctk.CTkLabel(frame_dir, text="Pasta dos CSVs (faturamento e devolução):",
                               text_color="#BBBBBB", font=ctk.CTkFont(size=13))
        lbl_csv.grid(row=3, column=0, sticky="w", padx=12, pady=(0, 2))

        frame_pasta2 = ctk.CTkFrame(frame_dir, fg_color="transparent")
        frame_pasta2.grid(row=4, column=0, sticky="ew", padx=12, pady=(0, 12))
        frame_pasta2.grid_columnconfigure(0, weight=1)

        self.entry_csv = ctk.CTkEntry(frame_pasta2, height=28, font=ctk.CTkFont(size=12),
                                      placeholder_text="Pasta que contém os CSVs...")
        self.entry_csv.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        if self.caminho_csv:
            self.entry_csv.insert(0, self.caminho_csv)

        btn_csv = ctk.CTkButton(frame_pasta2, text="Selecionar", width=85, height=28,
                                font=ctk.CTkFont(size=12),
                                command=self.selecionar_pasta_csv)
        btn_csv.grid(row=0, column=1)

        # ===== SEÇÃO: CONTROLES =====
        frame_control = ctk.CTkFrame(self.root)
        frame_control.grid(row=2, column=0, sticky="ew", padx=20, pady=(0, 8))
        frame_control.grid_columnconfigure((0, 1, 2), weight=1)

        self.btn_iniciar = ctk.CTkButton(frame_control, text="INICIAR",
                                         font=ctk.CTkFont(size=12, weight="bold"),
                                         height=32, fg_color="#2E7D32", hover_color="#1B5E20",
                                         command=self.iniciar_thread)
        self.btn_iniciar.grid(row=0, column=0, padx=8, pady=12, sticky="ew")

        self.btn_pausar = ctk.CTkButton(frame_control, text="PAUSAR",
                                        font=ctk.CTkFont(size=12, weight="bold"),
                                        height=32, fg_color="#F57C00", hover_color="#E65100",
                                        state="disabled", command=self.alternar_pausa)
        self.btn_pausar.grid(row=0, column=1, padx=8, pady=12, sticky="ew")

        self.btn_parar = ctk.CTkButton(frame_control, text="PARAR",
                                       font=ctk.CTkFont(size=12, weight="bold"),
                                       height=32, fg_color="#C62828", hover_color="#8B0000",
                                       state="disabled", command=self.parar_processo)
        self.btn_parar.grid(row=0, column=2, padx=8, pady=12, sticky="ew")

        # ===== SEÇÃO: STATUS E PROGRESSO =====
        frame_status = ctk.CTkFrame(self.root, fg_color="transparent")
        frame_status.grid(row=3, column=0, sticky="ew", padx=20, pady=(0, 2))
        frame_status.grid_columnconfigure(0, weight=1)

        self.lbl_status = ctk.CTkLabel(frame_status, text="Aguardando início...",
                                       font=ctk.CTkFont(size=11), text_color="#BBBBBB")
        self.lbl_status.grid(row=0, column=0, sticky="w", padx=5)

        self.progress = ctk.CTkProgressBar(frame_status, height=8)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(6, 2))
        self.progress.set(0)

        # ===== SEÇÃO: TERMINAL =====
        frame_log = ctk.CTkFrame(self.root, fg_color="transparent")
        frame_log.grid(row=4, column=0, sticky="nsew", padx=20, pady=(8, 15))
        self.root.grid_rowconfigure(4, weight=1)
        frame_log.grid_columnconfigure(0, weight=1)
        frame_log.grid_rowconfigure(1, weight=1)

        lbl_log = ctk.CTkLabel(frame_log, text="Terminal de Execução",
                               font=ctk.CTkFont(size=12, weight="bold"))
        lbl_log.grid(row=0, column=0, sticky="w", pady=(0, 4))

        self.log_area = ctk.CTkTextbox(frame_log, font=("Consolas", 12),
                                       fg_color="#1E1E1E", corner_radius=8)
        self.log_area.grid(row=1, column=0, sticky="nsew")
        self.log_area.configure(state="disabled")

        self.log("Aplicação iniciada. Configure os diretórios para começar.")

    # ================= HANDLERS DE PASTA =================
    def selecionar_pasta_work(self):
        d = filedialog.askdirectory(title="Selecione a pasta do Arquivo Base")
        if d:
            path_fixed = fix_path(d)
            self.caminho_work = path_fixed
            self.entry_work.delete(0, tk.END)
            self.entry_work.insert(0, path_fixed)
            self.config["work_dir"] = path_fixed
            salvar_config(self.config)
            self.log(f"Pasta base selecionada: {os.path.basename(path_fixed)}")

    def selecionar_pasta_csv(self):
        d = filedialog.askdirectory(title="Selecione a pasta dos CSVs")
        if d:
            path_fixed = fix_path(d)
            self.caminho_csv = path_fixed
            self.entry_csv.delete(0, tk.END)
            self.entry_csv.insert(0, path_fixed)
            self.config["dir_csvs"] = path_fixed
            salvar_config(self.config)
            self.log(f"Pasta CSVs selecionada: {os.path.basename(path_fixed)}")

    def abrir_configuracoes(self):
        d = DialogoConfig(self.root, self.config.copy())
        self.root.wait_window(d)
        if d.salvou:
            self.config = d.config_temp
            salvar_config(self.config)
            etapas = []
            if self.config.get("etapa1"): etapas.append("1")
            if self.config.get("etapa2"): etapas.append("2")
            if self.config.get("etapa3"): etapas.append("3")
            msg = f"Configurações salvas. Etapas ativas: {', '.join(etapas) if etapas else 'Nenhuma'}"
            self.log(msg)

    # ================= LOG =================
    def log(self, mensagem):
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        texto_log = f"[{timestamp}] {mensagem}\n"
        self.log_area.configure(state="normal")
        self.log_area.insert(tk.END, texto_log)
        self.log_area.see(tk.END)
        self.log_area.configure(state="disabled")
        print(f"[{timestamp}] {mensagem}")
        if self.log_file:
            try:
                self.log_file.write(texto_log)
                self.log_file.flush()
            except: pass

    # ================= CONTROLE =================
    def checar_status(self):
        while self.paused and not self.stop_event:
            time.sleep(0.1)
        if self.stop_event:
            raise Exception("Processo parado pelo usuário.")

    def iniciar_thread(self):
        # Validação antes de iniciar
        if not self.caminho_work or not os.path.exists(self.caminho_work):
            messagebox.showwarning("Atenção", "Selecione uma pasta base válida.")
            return
        if not self.config.get("etapa1") and not self.config.get("etapa2") and not self.config.get("etapa3"):
            messagebox.showwarning("Atenção", "Nenhuma etapa está ativa. Habilite ao menos uma em Configurações.")
            return

        self.stop_event = False
        self.running = True
        self.btn_iniciar.configure(state="disabled", text="EXECUTANDO...")
        self.btn_pausar.configure(state="normal")
        self.btn_parar.configure(state="normal")
        self.progress.set(0)
        threading.Thread(target=self.executar_processo, daemon=True).start()

    def alternar_pausa(self):
        self.paused = not self.paused
        if self.paused:
            self.log("--- PAUSADO (aguardando fim da etapa atual) ---")
            self.btn_pausar.configure(text="CONTINUAR", fg_color="#1976D2", hover_color="#0D47A1")
        else:
            self.log("--- CONTINUANDO ---")
            self.btn_pausar.configure(text="PAUSAR", fg_color="#F57C00", hover_color="#E65100")

    def parar_processo(self):
        if messagebox.askyesno("Confirmar", "Deseja realmente parar o processo?"):
            self.stop_event = True
            self.log("Solicitação de parada enviada...")

    def resetar_botoes(self):
        self.btn_iniciar.configure(state="normal", text="INICIAR")
        self.btn_pausar.configure(state="disabled", text="PAUSAR",
                                  fg_color="#F57C00", hover_color="#E65100")
        self.btn_parar.configure(state="disabled")

    # ================= EXCEL =================
    def matar_excel(self):
        self.log("Finalizando processos do Excel...")
        try:
            subprocess.run("taskkill /f /im excel.exe", shell=True,
                          creationflags=0x08000000,
                          stdout=subprocess.DEVNULL,
                          stderr=subprocess.DEVNULL)
        except: pass
        time.sleep(2)

    def aplicar_formatacao_negativos(self, range_obj):
        try:
            fc = range_obj.FormatConditions.Add(1, 6, "0")
            fc.Font.Color = COLOR_RED_TEXT
        except: pass

    def preparar_repescagem(self, lista_nomes_erro, pasta_envio):
        self.log("Limpando arquivos travados para repescagem...")
        self.matar_excel()
        cont = 0
        for nome_raw in lista_nomes_erro:
            try:
                nome_safe = limpar_nome_arquivo_seguro(nome_raw)
                if len(nome_safe) > 30: nome_safe = nome_safe[:30]
                nome_arq = f"CASHBACK - {nome_safe}.xlsx"
                caminho = fix_path(os.path.join(pasta_envio, nome_arq))
                if os.path.exists(caminho):
                    os.remove(caminho)
                    cont += 1
            except: pass
        self.log(f"Limpeza concluída. {cont} arquivos removidos.")
        time.sleep(2)

    # ================= PROCESSO PRINCIPAL =================
    def executar_processo(self):
        pythoncom.CoInitialize()
        excel = None
        self.log_file = None

        try:
            self.matar_excel()

            work_dir = fix_path(self.caminho_work)
            dir_csvs = fix_path(self.caminho_csv)

            if not work_dir or not os.path.exists(work_dir):
                raise Exception("Pasta de trabalho inválida.")

            if not dir_csvs or not os.path.exists(dir_csvs):
                self.log("AVISO: Pasta CSV inválida. Configure na tela principal.")
                dir_csvs = ""

            email_adm = self.config.get("email_adm", DEFAULT_EMAIL_ADM)

            datas = obter_infos_data()
            self.log(f"Iniciando processamento de {datas['mes_anterior_cap']}/{datas['ano']}")

            executar_etapa1 = bool(self.config.get("etapa1", True))
            executar_etapa2 = bool(self.config.get("etapa2", True))
            executar_etapa3 = bool(self.config.get("etapa3", True))

            nome_pasta_alvo = datas['nome_pasta']
            pasta_selecionada_nome = os.path.basename(os.path.normpath(work_dir))

            if pasta_selecionada_nome.lower() == nome_pasta_alvo.lower():
                pasta_mes = work_dir
            else:
                pasta_mes = fix_path(os.path.join(work_dir, nome_pasta_alvo))
                if not os.path.exists(pasta_mes): os.makedirs(pasta_mes)
                self.log(f"Pasta Alvo: {pasta_mes}")

            pasta_logs = os.path.join(pasta_mes, "REGISTRO_EXECUCAO")
            if not os.path.exists(pasta_logs): os.makedirs(pasta_logs)
            nome_log = f"Log_{datetime.datetime.now().strftime('%d-%m-%Y_%H-%M')}.txt"
            self.log_file = open(os.path.join(pasta_logs, nome_log), 'a', encoding='utf-8')

            self.checar_status()

            src_mestre = encontrar_arquivo_por_termo(work_dir, "base_template")
            if not src_mestre: src_mestre = encontrar_arquivo_por_termo(os.path.dirname(work_dir), "base_template")
            if not src_mestre: raise Exception("Arquivo base (base_template.xlsx) não encontrado.")

            sub_envio = fix_path(os.path.join(pasta_mes, "ENVIO E-MAIL"))
            if not os.path.exists(sub_envio): os.makedirs(sub_envio)

            path_mestre_copia = fix_path(os.path.join(pasta_mes, os.path.basename(src_mestre)))
            if fix_path(src_mestre) != path_mestre_copia:
                if not os.path.exists(path_mestre_copia):
                    shutil.copy2(src_mestre, path_mestre_copia)
                    self.log("Base copiada.")

            self.checar_status()

            src_envio = encontrar_arquivo_por_termo(work_dir, "Relatorio", ignorar_termo="relatorio_base")
            if src_envio:
                path_envio_copia = fix_path(os.path.join(sub_envio, os.path.basename(src_envio)))
                if fix_path(src_envio) != path_envio_copia:
                    if not os.path.exists(path_envio_copia):
                        shutil.copy2(src_envio, path_envio_copia)

            src_template = encontrar_arquivo_por_termo(work_dir, "relatorio_base")
            if not src_template: src_template = encontrar_arquivo_por_termo(os.path.dirname(work_dir), "relatorio_base")

            path_template_destino = fix_path(os.path.join(sub_envio, "relatorio_base.xlsx"))

            if src_template and os.path.exists(src_template):
                try:
                    if os.path.exists(path_template_destino): os.remove(path_template_destino)
                    shutil.copy2(src_template, path_template_destino)
                    self.log("Template preparado.")
                except Exception as e: self.log(f"AVISO: {e}")
            else: self.log("AVISO CRÍTICO: Template original não encontrado!")

            self.checar_status()

            excel = win32.Dispatch("Excel.Application")
            excel.Visible = True
            excel.DisplayAlerts = False
            excel.ScreenUpdating = True

            wb_mestre = None

            if executar_etapa1 or executar_etapa2:
                wb_mestre = excel.Workbooks.Open(path_mestre_copia)

            self.checar_status()

            # ========== ETAPA 1 ==========
            if executar_etapa1:
                self.log("Parte 1/3: Base Faturamento")
                self.lbl_status.configure(text="Processando Faturamento...")
                ws_fat = obter_planilha(wb_mestre, "Base faturamento")
                used = ws_fat.UsedRange
                if (used.Row + used.Rows.Count) > 1:
                    try: ws_fat.Range(f"A2:AM{used.Row + used.Rows.Count + 500}").ClearContents()
                    except: pass

                self.checar_status()

                f_csv = encontrar_arquivo_por_termo(dir_csvs, f"faturamento até {datas['dd_mm_yyyy']}")
                if f_csv and os.path.exists(f_csv):
                    wb_csv = excel.Workbooks.Open(f_csv)
                    ws_csv = wb_csv.Sheets(1)
                    lr = ws_csv.Cells(ws_csv.Rows.Count, 1).End(-4162).Row
                    if lr < 2: lr = ws_csv.UsedRange.Rows.Count
                    self.log(f"   Faturamento lido: {lr} linhas.")

                    self.checar_status()

                    if lr >= 2:
                        ws_csv.Range(f"A2:AM{lr}").Copy()
                        ws_fat.Range("A2").PasteSpecial(Paste=-4163)
                        ws_fat.Range(f"AN2:AN{lr}").FormulaLocal = '=SEERRO(SE(PROCV(I2;\'Lista LM\'!B:B;1;FALSO);"Loja Modelo");"")'
                    wb_csv.Close(False)
                else: self.log(f"ERRO: CSV Faturamento não encontrado em {dir_csvs}")

            self.checar_status()

            # ========== ETAPA 2 ==========
            if executar_etapa2:
                self.log("Parte 2/3: Base Devolução")
                self.lbl_status.configure(text="Processando Devolução...")
                ws_dev = obter_planilha(wb_mestre, "Base Devolução")
                used = ws_dev.UsedRange
                if (used.Row + used.Rows.Count) > 1:
                    try: ws_dev.Range(f"A2:V{used.Row + used.Rows.Count + 500}").ClearContents()
                    except: pass

                self.checar_status()

                f_csv = encontrar_arquivo_por_termo(dir_csvs, f"devolucao até {datas['dd_mm_yyyy']}")
                if f_csv and os.path.exists(f_csv):
                    wb_csv = excel.Workbooks.Open(f_csv)
                    ws_csv = wb_csv.Sheets(1)
                    lr = ws_csv.Cells(ws_csv.Rows.Count, 1).End(-4162).Row
                    if lr < 2: lr = ws_csv.UsedRange.Rows.Count
                    self.log(f"   Devolução lida: {lr} linhas.")

                    self.checar_status()

                    if lr >= 2:
                        ws_csv.Range(f"A2:V{lr}").Copy()
                        ws_dev.Range("A2").PasteSpecial(Paste=-4163)
                        ws_dev.Range(f"W2:W{lr}").FormulaLocal = '=SEERRO(PROCV(I2;\'Lista LM\'!B:E;4;FALSO);"")'
                        ws_dev.Range(f"X2:X{lr}").FormulaLocal = '=SEERRO(SE(PROCV(I2;\'Lista LM\'!B:B;1;FALSO);"Loja Modelo");"")'
                    wb_csv.Close(False)
                else: self.log(f"ERRO: CSV Devolução não encontrado em {dir_csvs}")

            self.checar_status()

            # ========== SALVAR APÓS ETAPAS 1 E 2 ==========
            if executar_etapa1 or executar_etapa2:
                wb_mestre.Save()
                self.log("Arquivo base salvo.")
            else:
                if executar_etapa3:
                    if not os.path.exists(path_mestre_copia):
                        raise Exception("Arquivo base não encontrado.")
                    wb_mestre = excel.Workbooks.Open(path_mestre_copia)

            # ========== ETAPA 3 ==========
            if executar_etapa3:
                self.checar_status()
                self.log("Parte 3/3: Gerando Relatórios e E-mails")
                self.lbl_status.configure(text="Processando clientes...")

                ws_resumo = obter_planilha(wb_mestre, "Resumo")
                ws_detalhe = obter_planilha(wb_mestre, "Detalhe E-mail")

                try:
                    ws_detalhe.PivotTables(1).RefreshTable()
                    ws_detalhe.PivotTables(2).RefreshTable()
                    time.sleep(2)
                except: pass

                self.log("Lendo dados...")

                # --- Vendas ---
                last_row_vendas = ws_detalhe.Cells(ws_detalhe.Rows.Count, "B").End(-4162).Row
                df_vendas_full = pd.DataFrame()
                if last_row_vendas >= 2:
                    vals = ws_detalhe.Range(f"A2:E{last_row_vendas}").Value
                    if last_row_vendas == 2: vals = [vals]
                    df_vendas_full = pd.DataFrame(vals)
                    df_vendas_full[[0, 1, 2]] = df_vendas_full[[0, 1, 2]].ffill()
                    df_vendas_full['KEY_COD'] = df_vendas_full[1].astype(str).str.replace('.0', '').str.strip()

                # --- Devoluções ---
                last_row_dev = ws_detalhe.Cells(ws_detalhe.Rows.Count, "H").End(-4162).Row
                df_dev_full = pd.DataFrame()
                if last_row_dev >= 2:
                    vals_d = ws_detalhe.Range(f"G2:K{last_row_dev}").Value
                    if last_row_dev == 2: vals_d = [vals_d]
                    df_dev_full = pd.DataFrame(vals_d)
                    df_dev_full[[0, 1, 2]] = df_dev_full[[0, 1, 2]].ffill()
                    df_dev_full['KEY_COD'] = df_dev_full[1].astype(str).str.replace('.0', '').str.strip()

                raw_resumo = ws_resumo.UsedRange.Value
                if not raw_resumo or len(raw_resumo) < 2:
                    raise Exception("Aba Resumo vazia.")

                cabecalho_idx = None
                for i, linha in enumerate(raw_resumo):
                    linha_str = [str(celula).strip() if celula is not None else "" for celula in linha]
                    if any('COD CLIENTE' in val.upper() for val in linha_str) and any('CLIENTE' in val.upper() for val in linha_str):
                        cabecalho_idx = i
                        break

                if cabecalho_idx is None:
                    raise Exception("Não foi possível encontrar a linha de cabeçalho na aba Resumo.")

                cabecalho = raw_resumo[cabecalho_idx]
                dados = raw_resumo[cabecalho_idx+1:]

                df_resumo = pd.DataFrame(dados, columns=cabecalho)
                df_resumo = df_resumo.dropna(how='all').reset_index(drop=True)

                COL_COD_CLIENTE = 'COD CLIENTE'
                COL_CLIENTE = 'CLIENTE'
                COL_NOME_CARTAO = 'Nome Cartão'
                COL_EMAIL_CLIENTE = 'E-mail Cliente'
                COL_OBS = 'Obs'
                COL_VALOR_FATURADO = 'Valor Faturado'
                COL_VALOR_DEVOLVIDO = 'Valor Devolvido'
                COL_FATURADO_LIQUIDO = 'Faturado (-) Devolução'
                COL_VERBA = 'Valor Verba'
                COL_EMAIL_REP = 'E-MAIL REP'
                COL_EMAIL_GER = 'E-MAIL GR'

                colunas_necessarias = [
                    COL_COD_CLIENTE, COL_CLIENTE, COL_NOME_CARTAO, COL_EMAIL_CLIENTE,
                    COL_OBS, COL_VALOR_FATURADO, COL_VALOR_DEVOLVIDO, COL_FATURADO_LIQUIDO,
                    COL_VERBA, COL_EMAIL_REP, COL_EMAIL_GER
                ]
                for col in colunas_necessarias:
                    if col not in df_resumo.columns:
                        self.log(f"ERRO: Coluna '{col}' não encontrada na planilha!")
                        raise Exception(f"Coluna obrigatória '{col}' não encontrada na aba Resumo.")

                self.log(f"Total linhas na aba Resumo: {len(df_resumo)}")
                if len(df_resumo) > 0:
                    qtd_cartao_ok = len(df_resumo[df_resumo[COL_OBS].astype(str).str.strip() == "Cartão ok"])
                    self.log(f"Linhas com 'Cartão ok': {qtd_cartao_ok}")
                else:
                    self.log("ALERTA: A tabela 'Resumo' está vazia!")

                outlook = win32.Dispatch("Outlook.Application")

                df_resumo_valid = df_resumo[
                    (df_resumo[COL_OBS].astype(str).str.strip() == "Cartão ok") &
                    (pd.to_numeric(df_resumo[COL_VERBA], errors='coerce') > 0)
                ].copy()

                self.log(f"Clientes válidos para processar: {len(df_resumo_valid)}")

                df_resumo_valid['NOME_NORM'] = df_resumo_valid[COL_NOME_CARTAO].apply(normalizar_texto)
                nomes_unicos = df_resumo_valid['NOME_NORM'].unique()

                def processar_grupo_nome(nome_norm, indice_atual, total_da_rodada):
                    mail = None
                    wb_anexo = None
                    try:
                        self.checar_status()

                        grupo = df_resumo_valid[df_resumo_valid['NOME_NORM'] == nome_norm]
                        if grupo.empty: return True

                        primeira_linha = grupo.iloc[0]
                        nome_cartao_real = str(primeira_linha[COL_NOME_CARTAO]).strip()
                        email_to = str(primeira_linha[COL_EMAIL_CLIENTE]).strip()
                        email_rep = str(primeira_linha[COL_EMAIL_REP]).strip()
                        email_ger = str(primeira_linha[COL_EMAIL_GER]).strip()

                        progresso_pct = (indice_atual / total_da_rodada)
                        self.progress.set(progresso_pct)
                        prefixo = f"[{indice_atual:02d}/{total_da_rodada:02d}]"
                        self.lbl_status.configure(text=f"{prefixo} {nome_cartao_real}")

                        self.checar_status()

                        lista_codigos = grupo[COL_COD_CLIENTE].astype(str).str.replace('.0', '').str.strip().tolist()

                        cols_header = [
                            COL_COD_CLIENTE, COL_CLIENTE, COL_NOME_CARTAO,
                            COL_VALOR_FATURADO, COL_VALOR_DEVOLVIDO, COL_FATURADO_LIQUIDO, COL_VERBA
                        ]
                        dados_header = grupo[cols_header].values.tolist()

                        df_vendas_cli = pd.DataFrame()
                        if not df_vendas_full.empty:
                            df_vendas_cli = df_vendas_full[df_vendas_full['KEY_COD'].isin(lista_codigos)]

                        df_dev_cli = pd.DataFrame()
                        if not df_dev_full.empty:
                            df_dev_cli = df_dev_full[df_dev_full['KEY_COD'].isin(lista_codigos)]

                        if not os.path.exists(path_template_destino):
                            raise Exception(f"Template não encontrado: {path_template_destino}")

                        nome_arquivo_safe = limpar_nome_arquivo_seguro(nome_cartao_real)
                        if len(nome_arquivo_safe) > 30: nome_arquivo_safe = nome_arquivo_safe[:30]
                        nome_anexo = f"CASHBACK - {nome_arquivo_safe}.xlsx"
                        f_final = fix_path(os.path.join(sub_envio, nome_anexo))

                        if os.path.exists(f_final):
                            try: os.remove(f_final)
                            except: pass

                        self.checar_status()
                        shutil.copy2(path_template_destino, f_final)

                        self.checar_status()
                        wb_anexo = excel.Workbooks.Open(f_final)
                        if wb_anexo is None:
                            raise Exception("FALHA GRAVE: Excel não abriu a cópia.")

                        ws_anexo = wb_anexo.Sheets(1)

                        qtd_header = len(dados_header)
                        if qtd_header > 1:
                            ws_anexo.Rows(f"4:{3+qtd_header-1}").Insert()

                        ws_anexo.Range(f"B3:H{3+qtd_header-1}").Value = dados_header
                        rng_hd = ws_anexo.Range(f"B3:H{3+qtd_header-1}")
                        rng_hd.Borders.LineStyle = 1
                        rng_hd.Borders.Color = COLOR_BORDER_GRAY
                        rng_hd.VerticalAlignment = -4108
                        rng_hd.WrapText = False
                        self.aplicar_formatacao_negativos(ws_anexo.Range(f"E3:H{3+qtd_header-1}"))

                        row_tot = 3 + qtd_header
                        ws_anexo.Cells(row_tot, 2).Value = "Total Geral"
                        ws_anexo.Cells(row_tot, 5).Formula = f"=SUM(E3:E{row_tot-1})"
                        ws_anexo.Cells(row_tot, 6).Formula = f"=SUM(F3:F{row_tot-1})"
                        ws_anexo.Cells(row_tot, 7).Formula = f"=SUM(G3:G{row_tot-1})"
                        ws_anexo.Cells(row_tot, 8).Formula = f"=SUM(H3:H{row_tot-1})"

                        rng_tot_h = ws_anexo.Range(f"B{row_tot}:H{row_tot}")
                        rng_tot_h.Interior.Color = COLOR_GRAY_TOTAL
                        rng_tot_h.Font.Bold = True
                        rng_tot_h.Borders.LineStyle = 1
                        rng_tot_h.Borders.Color = COLOR_BORDER_GRAY
                        rng_tot_h.VerticalAlignment = -4108
                        ws_anexo.Rows(row_tot).RowHeight = 17.25
                        ws_anexo.Range(f"E{row_tot}:H{row_tot}").NumberFormat = "R$ #.##0,00"
                        self.aplicar_formatacao_negativos(ws_anexo.Range(f"E{row_tot}:H{row_tot}"))

                        ws_anexo.Range(f"B{row_tot+1}:F5000").Clear()
                        start_vendas = row_tot + 2

                        r_tit_v = ws_anexo.Range(f"B{start_vendas}:F{start_vendas}")
                        r_tit_v.Merge()
                        r_tit_v.Value = "VENDAS"
                        r_tit_v.Font.Bold = True
                        r_tit_v.Font.Color = COLOR_WHITE_TEXT
                        r_tit_v.Interior.Color = COLOR_RED_TITLE
                        r_tit_v.HorizontalAlignment = -4108
                        r_tit_v.VerticalAlignment = -4108
                        r_tit_v.Borders.LineStyle = 1
                        r_tit_v.Borders.Color = COLOR_BORDER_GRAY
                        ws_anexo.Rows(start_vendas).RowHeight = 23.25

                        rh_v = start_vendas + 1
                        heads_v = ["Cód. Rede", "Cod. Cliente", "Nome Cliente", "Nota Fiscal", "Soma Valor Total"]
                        rng_h_v = ws_anexo.Range(f"B{rh_v}:F{rh_v}")
                        rng_h_v.Value = heads_v
                        rng_h_v.Font.Bold = True
                        rng_h_v.HorizontalAlignment = -4108
                        rng_h_v.VerticalAlignment = -4108
                        rng_h_v.Borders.LineStyle = 1
                        rng_h_v.Borders.Color = COLOR_BORDER_GRAY
                        rng_h_v.WrapText = True
                        ws_anexo.Rows(rh_v).RowHeight = 31.5

                        next_row = rh_v + 1
                        if not df_vendas_cli.empty:
                            lista_v = df_vendas_cli.iloc[:, 0:5].values.tolist()
                            qtd = len(lista_v)
                            ws_anexo.Range(f"B{next_row}:F{next_row+qtd-1}").Value = lista_v
                            rng_fmt = ws_anexo.Range(f"B{next_row}:F{next_row+qtd-1}")
                            rng_fmt.Borders.LineStyle = 1
                            rng_fmt.Borders.Color = COLOR_BORDER_GRAY
                            rng_fmt.VerticalAlignment = -4108
                            rng_fmt.WrapText = False
                            ws_anexo.Rows(f"{next_row}:{next_row+qtd-1}").RowHeight = 15
                            ws_anexo.Range(f"F{next_row}:F{next_row+qtd-1}").NumberFormat = "#.##0,00"
                            self.aplicar_formatacao_negativos(ws_anexo.Range(f"F{next_row}:F{next_row+qtd-1}"))
                            rt = next_row + qtd
                            ws_anexo.Cells(rt, 2).Value = "Total Geral"
                            ws_anexo.Cells(rt, 6).Formula = f"=SUM(F{next_row}:F{rt-1})"
                            ws_anexo.Cells(rt, 6).NumberFormat = "#.##0,00"
                            self.aplicar_formatacao_negativos(ws_anexo.Cells(rt, 6))
                            rng_t = ws_anexo.Range(f"B{rt}:F{rt}")
                            rng_t.Interior.Color = COLOR_GRAY_TOTAL
                            rng_t.Font.Bold = True
                            rng_t.Borders.LineStyle = 1
                            rng_t.Borders.Color = COLOR_BORDER_GRAY
                            rng_t.VerticalAlignment = -4108
                            ws_anexo.Rows(rt).RowHeight = 17.25
                            next_row = rt + 2
                        else:
                            ws_anexo.Cells(next_row, 2).Value = "Sem dados."
                            next_row += 2

                        if not df_dev_cli.empty:
                            r_tit = ws_anexo.Range(f"B{next_row}:F{next_row}")
                            r_tit.UnMerge()
                            r_tit.Merge()
                            r_tit.Value = "DEVOLUÇÕES"
                            r_tit.Font.Bold = True
                            r_tit.Font.Color = COLOR_WHITE_TEXT
                            r_tit.Interior.Color = COLOR_RED_TITLE
                            r_tit.HorizontalAlignment = -4108
                            r_tit.VerticalAlignment = -4108
                            r_tit.Borders.LineStyle = 1
                            r_tit.Borders.Color = COLOR_BORDER_GRAY
                            ws_anexo.Rows(next_row).RowHeight = 23.25

                            rh = next_row + 1
                            heads = ["Cód. Rede", "Cod. Cliente", "Nome Cliente", "Num. Docto", "Devolução Total"]
                            rng_heads = ws_anexo.Range(f"B{rh}:F{rh}")
                            rng_heads.Value = heads
                            rng_heads.Font.Bold = True
                            rng_heads.HorizontalAlignment = -4108
                            rng_heads.VerticalAlignment = -4108
                            rng_heads.WrapText = True
                            rng_heads.Borders.LineStyle = 1
                            rng_heads.Borders.Color = COLOR_BORDER_GRAY
                            ws_anexo.Rows(rh).RowHeight = 31.5

                            lista_d = df_dev_cli.iloc[:, 0:5].values.tolist()
                            qtd_d = len(lista_d)
                            ws_anexo.Range(f"B{rh+1}:F{rh+qtd_d}").Value = lista_d
                            rng_d = ws_anexo.Range(f"B{rh+1}:F{rh+qtd_d}")
                            rng_d.Borders.LineStyle = 1
                            rng_d.Borders.Color = COLOR_BORDER_GRAY
                            rng_d.VerticalAlignment = -4108
                            rng_d.WrapText = False
                            ws_anexo.Rows(f"{rh+1}:{rh+qtd_d}").RowHeight = 15
                            ws_anexo.Range(f"F{rh+1}:F{rh+qtd_d}").NumberFormat = "#.##0,00"
                            self.aplicar_formatacao_negativos(ws_anexo.Range(f"F{rh+1}:F{rh+qtd_d}"))

                            rtd = rh + qtd_d + 1
                            ws_anexo.Cells(rtd, 2).Value = "Total Geral"
                            ws_anexo.Cells(rtd, 6).Formula = f"=SUM(F{rh+1}:F{rtd-1})"
                            ws_anexo.Cells(rtd, 6).NumberFormat = "#.##0,00"
                            self.aplicar_formatacao_negativos(ws_anexo.Cells(rtd, 6))
                            rng_td = ws_anexo.Range(f"B{rtd}:F{rtd}")
                            rng_td.Interior.Color = COLOR_GRAY_TOTAL
                            rng_td.Font.Bold = True
                            rng_td.VerticalAlignment = -4108
                            rng_td.Borders.LineStyle = 1
                            rng_td.Borders.Color = COLOR_BORDER_GRAY
                            ws_anexo.Rows(rtd).RowHeight = 17.25

                        ws_anexo.Columns("C:H").AutoFit()

                        self.checar_status()

                        wb_anexo.Save()
                        wb_anexo.Close(False)
                        wb_anexo = None

                        self.checar_status()

                        mail = outlook.CreateItem(0)
                        mail.To = email_to
                        ccs = [email_rep, email_ger, email_adm]
                        mail.CC = ";".join([c for c in ccs if c and str(c) != 'nan'])
                        mail.Subject = f"CASHBACK - {datas['mes_extenso'].upper()}/{datas['ano']} - CARTÃO {nome_cartao_real}"
                        corpo = f"""<div style="font-family: 'Calibri', sans-serif; font-size: 11pt; color: #000000;">
                        <p>Primeiramente agradecemos sua participação no programa.</p>
                        <p>O crédito do seu cartão cash back referente ao mês de {datas['mes_anterior_cap']}/{datas['ano']} já está disponível para uso.</p>
                        <p>Segue em anexo os valores.</p>
                        </div>"""

                        mail.Display()
                        mail.HTMLBody = corpo + mail.HTMLBody

                        tem_anexo = False
                        caminho_anexo_abs = os.path.abspath(f_final)

                        if f_final and os.path.exists(caminho_anexo_abs):
                            for tentativa in range(5):
                                self.checar_status()
                                try:
                                    if os.path.getsize(caminho_anexo_abs) > 0:
                                        self.checar_status()
                                        mail.Attachments.Add(caminho_anexo_abs)
                                        if mail.Attachments.Count > 0:
                                            tem_anexo = True
                                            break
                                except: pass
                                time.sleep(1)

                            if not tem_anexo:
                                raise Exception("FALHA CRÍTICA: O anexo não foi inserido no e-mail.")
                        else:
                            self.log(f"ALERTA: Arquivo não existe: {caminho_anexo_abs}")

                        mail.Save()
                        if tem_anexo:
                            mail.Close(0)

                        self.log(f"{prefixo} E-mail gerado: {nome_cartao_real}")
                        return True

                    except Exception as e:
                        if wb_anexo:
                            try: wb_anexo.Close(False)
                            except: pass
                        raise e

                lista_processamento = nomes_unicos.tolist()

                while True:
                    ERROS_ENCONTRADOS = []
                    total_rodada = len(lista_processamento)

                    for i, nome_norm in enumerate(lista_processamento, 1):
                        try:
                            self.checar_status()
                        except:
                            ERROS_ENCONTRADOS = []
                            break

                        try:
                            pythoncom.PumpWaitingMessages()
                            sucesso = processar_grupo_nome(nome_norm, i, total_rodada)
                            if not sucesso:
                                raise Exception("Falha interna.")
                        except Exception as e:
                            self.log(f"ERRO [{nome_norm}]: {str(e)}")
                            ERROS_ENCONTRADOS.append(nome_norm)

                    if self.stop_event: break
                    if not ERROS_ENCONTRADOS: break

                    dialogo = DialogoErroScroll(self.root, ERROS_ENCONTRADOS)

                    if dialogo.resultado:
                        self.log(f"Repescagem para {len(ERROS_ENCONTRADOS)} clientes...")
                        self.preparar_repescagem(ERROS_ENCONTRADOS, sub_envio)

                        excel = win32.Dispatch("Excel.Application")
                        excel.Visible = True
                        excel.DisplayAlerts = False
                        excel.ScreenUpdating = True

                        if os.path.exists(path_mestre_copia):
                            wb_mestre = excel.Workbooks.Open(path_mestre_copia)
                        else:
                            raise Exception("Arquivo mestre não encontrado durante repescagem.")

                        lista_processamento = ERROS_ENCONTRADOS
                    else:
                        self.log("Repescagem cancelada pelo usuário.")
                        break

                wb_mestre.Close(False)
                excel.Quit()
                self.log("=== PROCESSO FINALIZADO ===")
                self.lbl_status.configure(text="Finalizado")
                self.progress.set(1)
                messagebox.showinfo("Sucesso", "Automação Concluída!")

        except Exception as e:
            self.log(f"ERRO: {e}")
            messagebox.showerror("Erro", str(e))
        finally:
            if self.log_file: self.log_file.close()
            self.running = False
            self.resetar_botoes()

if __name__ == "__main__":
    try:
        from ctypes import windll
        myappid = 'portfolio.cashback'
        windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
    except ImportError:
        pass

    root = ctk.CTk()
    AutomacaoCashback(root)
    root.mainloop()