import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import smtplib
from core.email_sender import EmailSender
from core.extractor import extract_from_excel, extract_from_pdf, extract_from_text
import os
import sys
import json

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BASE_DIR, "automail_config.json")


class AutoMailApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("AutoMail ATI-PE")
        self.geometry("1050x760")
        self.minsize(960, 680)

        self.extracted_contacts = []
        self.attachments = []
        self.inline_images = []
        self.footer_image = None

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- Sidebar ---
        self.sidebar_frame = ctk.CTkFrame(self, width=210, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_propagate(False)
        self.sidebar_frame.grid_rowconfigure(5, weight=1)

        ctk.CTkLabel(self.sidebar_frame, text="AutoMail\n🚀 ATI-PE",
                     font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, padx=15, pady=(25, 15))

        _btn_cfg = dict(height=36, anchor="w", font=ctk.CTkFont(size=13))
        ctk.CTkButton(self.sidebar_frame, text="⚙️  Configurações", **_btn_cfg,
                      command=lambda: self.select_frame("config")).grid(row=1, column=0, padx=15, pady=6, sticky="ew")
        ctk.CTkButton(self.sidebar_frame, text="📁  Extração de Dados", **_btn_cfg,
                      command=lambda: self.select_frame("extract")).grid(row=2, column=0, padx=15, pady=6, sticky="ew")
        ctk.CTkButton(self.sidebar_frame, text="📧  Compor E-mail", **_btn_cfg,
                      command=lambda: self.select_frame("compose")).grid(row=3, column=0, padx=15, pady=6, sticky="ew")
        ctk.CTkButton(self.sidebar_frame, text="📊  Logs & Envio", **_btn_cfg,
                      fg_color="transparent", border_width=2, text_color=("gray10", "#DCE4EE"),
                      command=lambda: self.select_frame("logs")).grid(row=4, column=0, padx=15, pady=6, sticky="ew")

        ctk.CTkLabel(self.sidebar_frame, text="Aparência:", anchor="w").grid(row=6, column=0, padx=15, pady=(8, 0))
        ctk.CTkOptionMenu(self.sidebar_frame, values=["Light", "Dark", "System"],
                          command=self.change_appearance_mode_event).grid(row=7, column=0, padx=15, pady=(6, 18))

        # --- Frames das seções ---
        self.config_frame  = self.create_config_frame()
        self.extract_frame = self.create_extract_frame()
        self.compose_frame = self.create_compose_frame()
        self.logs_frame    = self.create_logs_frame()

        self.select_frame("config")
        self.load_config()

    # ── Navegação ──────────────────────────────────────────────────────────

    def select_frame(self, name):
        for f in (self.config_frame, self.extract_frame, self.compose_frame, self.logs_frame):
            f.grid_forget()
        {"config": self.config_frame, "extract": self.extract_frame,
         "compose": self.compose_frame, "logs": self.logs_frame}[name].grid(
            row=0, column=1, padx=18, pady=18, sticky="nsew")

    def change_appearance_mode_event(self, mode):
        ctk.set_appearance_mode(mode)

    # ── Config: salvar / carregar ───────────────────────────────────────────

    def save_config(self):
        cfg = {
            "gmail_user":      self.gmail_user.get().strip(),
            "gmail_pass":      self.gmail_pass.get().strip(),
            "smtp_host":       self.smtp_host_entry.get().strip(),
            "smtp_port":       self.smtp_port_entry.get().strip(),
            "use_tls":         self.use_tls_var.get(),
            "limitless_user":  self.limitless_user.get().strip(),
            "limitless_pass":  self.limitless_pass.get().strip(),
            "sogo_user":       self.sogo_user.get().strip(),
            "sogo_pass":       self.sogo_pass.get().strip(),
            "sender_name":     self.sender_name_entry.get().strip(),
            "reply_to":        self.reply_to_entry.get().strip(),
            "save_to_sent":    self.save_to_sent_var.get(),
            "imap_sogo_host":  self.imap_host_entry.get().strip(),
            "imap_sogo_port":  self.imap_port_entry.get().strip(),
            "imap_sogo_ssl":   self.imap_ssl_var.get(),
        }
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
            messagebox.showinfo("Salvo", "✔ Configurações salvas com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro ao Salvar", str(e))

    def load_config(self):
        if not os.path.exists(CONFIG_FILE):
            return
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)

            def fill(entry, key, default=""):
                entry.delete(0, "end")
                entry.insert(0, cfg.get(key, default))

            fill(self.gmail_user,      "gmail_user")
            fill(self.gmail_pass,      "gmail_pass")
            fill(self.smtp_host_entry, "smtp_host", "antispamout.ati.pe.gov.br")
            fill(self.smtp_port_entry, "smtp_port", "587")
            self.use_tls_var.set(cfg.get("use_tls", True))
            fill(self.limitless_user,  "limitless_user")
            fill(self.limitless_pass,  "limitless_pass")

            sogo_u = cfg.get("sogo_user", "")
            if sogo_u:
                self.enable_sogo_inputs()
                self.sogo_user.delete(0, "end"); self.sogo_user.insert(0, sogo_u)
                self.sogo_pass.delete(0, "end"); self.sogo_pass.insert(0, cfg.get("sogo_pass", ""))

            fill(self.sender_name_entry, "sender_name")
            fill(self.reply_to_entry,    "reply_to")

            self.save_to_sent_var.set(cfg.get("save_to_sent", False))
            fill(self.imap_host_entry, "imap_sogo_host")
            fill(self.imap_port_entry, "imap_sogo_port", "993")
            self.imap_ssl_var.set(cfg.get("imap_sogo_ssl", True))
        except Exception as e:
            print(f"Erro ao carregar config: {e}")

    # ── Criação das telas ───────────────────────────────────────────────────

    def create_config_frame(self):
        # Outer frame fornece a borda visual; scroll = conteúdo rolável
        outer = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray95", "gray15"))
        outer.grid_columnconfigure(0, weight=1)
        outer.grid_rowconfigure(0, weight=1)

        scroll = ctk.CTkScrollableFrame(outer, fg_color="transparent")
        scroll.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        scroll.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(scroll, text="⚙️  Configuração das Contas",
                     font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, pady=(14, 10), sticky="w", padx=14)

        # ── Gmail ──
        g = ctk.CTkFrame(scroll, corner_radius=8)
        g.grid(row=1, column=0, sticky="ew", padx=14, pady=6)
        g.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(g, text="1. Conta Gmail  (e-mails externos)",
                     font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, sticky="w", padx=16, pady=(10, 4))
        self.gmail_user = ctk.CTkEntry(g, placeholder_text="Seu e-mail @gmail.com")
        self.gmail_user.grid(row=1, column=0, padx=16, pady=4, sticky="ew")
        self.gmail_pass = ctk.CTkEntry(g, placeholder_text="Senha de Aplicativo (16 letras)", show="*")
        self.gmail_pass.grid(row=2, column=0, padx=16, pady=4, sticky="ew")
        ctk.CTkLabel(g, text="ℹ️  Gere uma 'Senha de APP' em myaccount.google.com → Segurança.",
                     font=ctk.CTkFont(size=11, slant="italic")).grid(row=3, column=0, sticky="w", padx=16, pady=(0, 10))

        # ── SMTP Dedicado / Limitless ──
        lf = ctk.CTkFrame(scroll, corner_radius=8)
        lf.grid(row=2, column=0, sticky="ew", padx=14, pady=6)
        lf.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(lf, text="2. Servidor SMTP Dedicado  (para identidade Sogo)",
                     font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, sticky="w", padx=16, pady=(10, 4))

        srv = ctk.CTkFrame(lf, fg_color="transparent")
        srv.grid(row=1, column=0, padx=16, pady=4, sticky="w")
        self.smtp_host_entry = ctk.CTkEntry(srv, placeholder_text="Host SMTP", width=240)
        self.smtp_host_entry.insert(0, "antispamout.ati.pe.gov.br")
        self.smtp_host_entry.grid(row=0, column=0, padx=(0, 6))
        self.smtp_port_entry = ctk.CTkEntry(srv, placeholder_text="Porta", width=64)
        self.smtp_port_entry.insert(0, "587")
        self.smtp_port_entry.grid(row=0, column=1, padx=6)
        self.use_tls_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(srv, text="SSL/TLS", variable=self.use_tls_var).grid(row=0, column=2, padx=10)

        self.limitless_user = ctk.CTkEntry(lf, placeholder_text="Usuário SMTP (ex: conta@gmail.com)")
        self.limitless_user.grid(row=2, column=0, padx=16, pady=4, sticky="ew")
        self.limitless_pass = ctk.CTkEntry(lf, placeholder_text="Senha SMTP", show="*")
        self.limitless_pass.grid(row=3, column=0, padx=16, pady=4, sticky="ew")

        bb = ctk.CTkFrame(lf, fg_color="transparent")
        bb.grid(row=4, column=0, padx=16, pady=(6, 12), sticky="w")
        self.btn_test_smtp = ctk.CTkButton(bb, text="🔌  Testar Conexão", width=150,
                                           fg_color="#2B2D42", hover_color="#1A1B28",
                                           command=self.test_smtp_connection)
        self.btn_test_smtp.grid(row=0, column=0, padx=(0, 12))
        self.lbl_smtp_status = ctk.CTkLabel(bb, text="Aguardando...", text_color="gray")
        self.lbl_smtp_status.grid(row=0, column=1)

        # ── Identidade Sogo ──
        sf = ctk.CTkFrame(scroll, corner_radius=8, fg_color="transparent", border_width=1, border_color="gray")
        sf.grid(row=3, column=0, sticky="ew", padx=14, pady=6)
        sf.grid_columnconfigure(0, weight=1)
        self.sogo_title = ctk.CTkLabel(sf, text="3. Identidade Institucional Sogo  (.pe.gov.br)",
                                       font=ctk.CTkFont(weight="bold"), text_color="gray")
        self.sogo_title.grid(row=0, column=0, sticky="w", padx=16, pady=(10, 4))
        self.sogo_user = ctk.CTkEntry(sf, placeholder_text="E-mail institucional Sogo", state="disabled")
        self.sogo_user.grid(row=1, column=0, padx=16, pady=4, sticky="ew")
        self.sogo_pass = ctk.CTkEntry(sf, placeholder_text="Senha institucional (opcional)", show="*", state="disabled")
        self.sogo_pass.grid(row=2, column=0, padx=16, pady=4, sticky="ew")
        self.sogo_hint = ctk.CTkLabel(sf, text="🔒  Conecte o SMTP Limitless primeiro para liberar.",
                                      font=ctk.CTkFont(size=11, slant="italic"), text_color="gray")
        self.sogo_hint.grid(row=3, column=0, sticky="w", padx=16, pady=(0, 10))

        # ── IMAP / Caixa de Enviados ──
        imf = ctk.CTkFrame(scroll, corner_radius=8)
        imf.grid(row=4, column=0, sticky="ew", padx=14, pady=6)
        imf.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(imf, text="4. Caixa de Enviados (IMAP  — opcional)",
                     font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, sticky="w", padx=16, pady=(10, 4))

        self.save_to_sent_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(imf, text="Salvar cópia em 'Enviados' após cada envio",
                        variable=self.save_to_sent_var).grid(row=1, column=0, padx=16, pady=4, sticky="w")

        ctk.CTkLabel(imf, text="• Gmail: automático via imap.gmail.com  |  • Sogo: configure o servidor abaixo:",
                     font=ctk.CTkFont(size=11, slant="italic"), text_color="gray").grid(
            row=2, column=0, sticky="w", padx=16, pady=(0, 4))

        im_srv = ctk.CTkFrame(imf, fg_color="transparent")
        im_srv.grid(row=3, column=0, padx=16, pady=4, sticky="w")
        self.imap_host_entry = ctk.CTkEntry(im_srv, placeholder_text="Host IMAP Sogo (ex: imap.pe.gov.br)", width=240)
        self.imap_host_entry.grid(row=0, column=0, padx=(0, 6))
        self.imap_port_entry = ctk.CTkEntry(im_srv, placeholder_text="Porta", width=64)
        self.imap_port_entry.insert(0, "993")
        self.imap_port_entry.grid(row=0, column=1, padx=6)
        self.imap_ssl_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(im_srv, text="SSL", variable=self.imap_ssl_var).grid(row=0, column=2, padx=10)

        ctk.CTkLabel(imf, text="Credenciais reutilizadas: conta Sogo (seção 3) para .pe.gov.br  |  Gmail (seção 1) para externos.",
                     font=ctk.CTkFont(size=11, slant="italic"), text_color="gray").grid(
            row=4, column=0, sticky="w", padx=16, pady=(0, 12))

        # ── Botão Salvar ──
        ctk.CTkButton(scroll, text="💾  Salvar Todas as Configurações",
                      fg_color="#2E7D32", hover_color="#1B5E20", height=40,
                      command=self.save_config).grid(row=5, column=0, padx=14, pady=(10, 16), sticky="w")

        return outer

    def create_extract_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray95", "gray15"))
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(5, weight=1)

        ctk.CTkLabel(frame, text="📁  Extração de Contatos",
                     font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, pady=(14, 10), sticky="w", padx=18)

        # Botões de arquivo
        bf = ctk.CTkFrame(frame, fg_color="transparent")
        bf.grid(row=1, column=0, sticky="w", padx=18, pady=(0, 4))
        ctk.CTkButton(bf, text="📊  Planilha / CSV", command=self.load_spreadsheet).grid(row=0, column=0, padx=(0, 6))
        ctk.CTkButton(bf, text="📄  PDF",             command=self.load_pdf).grid(row=0, column=1, padx=6)
        ctk.CTkButton(bf, text="📝  TXT",             command=self.load_txt).grid(row=0, column=2, padx=6)

        # Área de cola manual
        ctk.CTkLabel(frame,
                     text="✏️  Cole e-mails ou texto livre abaixo (por linha, vírgula ou corrido):",
                     font=ctk.CTkFont(weight="bold")).grid(row=2, column=0, sticky="sw", padx=18, pady=(10, 0))

        self.manual_paste_box = ctk.CTkTextbox(frame, height=100, font=ctk.CTkFont(family="Consolas", size=12))
        self.manual_paste_box.grid(row=3, column=0, padx=18, pady=(2, 4), sticky="ew")

        af = ctk.CTkFrame(frame, fg_color="transparent")
        af.grid(row=4, column=0, padx=18, pady=(0, 6), sticky="w")
        ctk.CTkButton(af, text="⚡  Processar e Adicionar", command=self.parse_manual_input).grid(row=0, column=0, padx=(0, 10))
        ctk.CTkButton(af, text="🗑️  Limpar Lista", fg_color="#B71C1C", hover_color="#7F0000",
                      width=140, command=self.clear_contacts).grid(row=0, column=1)

        # Lista de contatos (expansível)
        self.contact_textbox = ctk.CTkTextbox(frame, font=ctk.CTkFont(family="Consolas", size=12))
        self.contact_textbox.grid(row=5, column=0, padx=18, pady=(2, 4), sticky="nsew")
        self.contact_textbox.insert("0.0", "Nenhum contato carregado ainda.")
        self.contact_textbox.configure(state="disabled")

        self.lbl_total_contacts = ctk.CTkLabel(frame, text="Total Extraído: 0", font=ctk.CTkFont(weight="bold"))
        self.lbl_total_contacts.grid(row=6, column=0, sticky="w", padx=18, pady=(0, 10))

        return frame

    def create_compose_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray95", "gray15"))
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(5, weight=1)

        ctk.CTkLabel(frame, text="📧  Composição de E-mail",
                     font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, pady=(14, 8), sticky="w", padx=18)

        # Destinatário único
        df = ctk.CTkFrame(frame, fg_color="transparent")
        df.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 6))
        df.grid_columnconfigure(1, weight=1)
        self.single_dest_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(df, text="Destinatário Único (ignora extração)",
                        variable=self.single_dest_var,
                        command=self.toggle_single_dest).grid(row=0, column=0, sticky="w")
        self.single_email_entry = ctk.CTkEntry(df, placeholder_text="E-mail do receptor...", state="disabled")
        self.single_email_entry.grid(row=0, column=1, padx=(12, 0), sticky="ew")

        # Card: Remetente / CC / BCC / Assunto
        tf = ctk.CTkFrame(frame, corner_radius=8)
        tf.grid(row=2, column=0, sticky="ew", padx=18, pady=6)
        tf.grid_columnconfigure(1, weight=1)
        tf.grid_columnconfigure(3, weight=1)

        _lbl = dict(font=ctk.CTkFont(weight="bold"))
        ctk.CTkLabel(tf, text="Remetente:", **_lbl).grid(row=0, column=0, sticky="w", padx=(14, 6), pady=(10, 4))
        self.sender_name_entry = ctk.CTkEntry(tf, placeholder_text="Nome exibido (ex: ATI-PE)")
        self.sender_name_entry.grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=(10, 4))
        ctk.CTkLabel(tf, text="Responder P/:", **_lbl).grid(row=0, column=2, sticky="w", padx=(0, 6), pady=(10, 4))
        self.reply_to_entry = ctk.CTkEntry(tf, placeholder_text="E-mail (opcional)")
        self.reply_to_entry.grid(row=0, column=3, sticky="ew", padx=(0, 14), pady=(10, 4))

        ctk.CTkLabel(tf, text="CC:", **_lbl).grid(row=1, column=0, sticky="w", padx=(14, 6), pady=4)
        self.cc_entry = ctk.CTkEntry(tf, placeholder_text="Cópia — separar por vírgula")
        self.cc_entry.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=4)
        ctk.CTkLabel(tf, text="BCC:", **_lbl).grid(row=1, column=2, sticky="w", padx=(0, 6), pady=4)
        self.bcc_entry = ctk.CTkEntry(tf, placeholder_text="Cópia Oculta — separar por vírgula")
        self.bcc_entry.grid(row=1, column=3, sticky="ew", padx=(0, 14), pady=4)

        ctk.CTkLabel(tf, text="Assunto:", **_lbl).grid(row=2, column=0, sticky="w", padx=(14, 6), pady=(4, 12))
        self.email_subject = ctk.CTkEntry(tf, placeholder_text="Assunto do e-mail...")
        self.email_subject.grid(row=2, column=1, columnspan=3, sticky="ew", padx=(0, 14), pady=(4, 12))

        # Botões de mídia
        mf = ctk.CTkScrollableFrame(frame, orientation="horizontal", height=50, fg_color="transparent")
        mf.grid(row=3, column=0, padx=18, pady=(0, 4), sticky="ew")
        ctk.CTkButton(mf, text="📎 Anexo",  width=100, command=self.load_attachments).grid(row=0, column=0, padx=2)
        ctk.CTkButton(mf, text="🖼️ Corpo",  width=100, fg_color="#E07A5F", hover_color="#C06A4F",
                      command=self.load_inline_images).grid(row=0, column=1, padx=2)
        ctk.CTkButton(mf, text="📝 Rodapé", width=100, fg_color="#457B9D", hover_color="#1D3557",
                      command=self.load_footer_image).grid(row=0, column=2, padx=2)
        ctk.CTkButton(mf, text="👁️ Gerenciar", width=120, fg_color="#2B2D42", hover_color="#1A1B28",
                      command=self.open_attachment_manager).grid(row=0, column=3, padx=(14, 2))
        self.lbl_inline_imgs = ctk.CTkLabel(mf, text="", text_color="#E07A5F",
                                            font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_inline_imgs.grid(row=0, column=4, padx=10)
        self.lbl_attachments = ctk.CTkLabel(mf, text="", text_color="gray", font=ctk.CTkFont(size=1))
        self.lbl_attachments.grid(row=0, column=5, padx=4)

        # Corpo do e-mail
        ctk.CTkLabel(frame,
                     text="Mensagem  (variáveis: {nome}, {email}  |  Enter = nova linha):",
                     font=ctk.CTkFont(weight="bold")).grid(row=4, column=0, sticky="sw", padx=18, pady=(8, 0))
        self.email_body = ctk.CTkTextbox(frame, font=ctk.CTkFont(size=14))
        self.email_body.grid(row=5, column=0, padx=18, pady=(4, 14), sticky="nsew")
        self.email_body.insert("0.0", "Olá {nome},\n\nEste é um e-mail automático.\n\nAtenciosamente,\nEquipe")

        return frame

    def create_logs_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray95", "gray15"))
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(3, weight=1)

        ctk.CTkLabel(frame, text="🚀  Disparo e Monitoramento",
                     font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, pady=(14, 10), sticky="w", padx=18)

        rf = ctk.CTkFrame(frame, corner_radius=8)
        rf.grid(row=1, column=0, sticky="ew", padx=18, pady=6)
        ctk.CTkLabel(rf, text="Regras Ativas:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=14, pady=12)
        ctk.CTkLabel(rf, text="▸ Domínios '.pe.gov.br' → Rota Sogo Institucional\n"
                              "▸ Outros domínios → Rota Gmail Externa",
                     text_color="gray").grid(row=0, column=1, padx=10, pady=12)

        self.btn_start = ctk.CTkButton(frame, text="▶  INICIAR DISPARO AUTOMÁTICO",
                                       fg_color="#2E7D32", hover_color="#1B5E20", height=46,
                                       font=ctk.CTkFont(size=16, weight="bold"),
                                       command=self.start_dispatch)
        self.btn_start.grid(row=2, column=0, pady=12, padx=18, sticky="ew")

        self.log_textbox = ctk.CTkTextbox(frame, font=ctk.CTkFont(family="Consolas", size=12))
        self.log_textbox.grid(row=3, column=0, padx=18, pady=(0, 6), sticky="nsew")
        self.log_textbox.configure(state="disabled")

        self.progressbar = ctk.CTkProgressBar(frame, progress_color="#2E7D32")
        self.progressbar.grid(row=4, column=0, padx=18, pady=(0, 16), sticky="ew")
        self.progressbar.set(0)

        return frame

    # ── Ações de Configuração SMTP ─────────────────────────────────────────

    def test_smtp_connection(self):
        user = self.limitless_user.get().strip()
        pw   = self.limitless_pass.get().strip()
        host = self.smtp_host_entry.get().strip()
        port = self.smtp_port_entry.get().strip()
        if not all([user, pw, host, port]):
            messagebox.showerror("Erro", "Preencha Host, Porta, Usuário e Senha do SMTP antes de testar.")
            return
        self.btn_test_smtp.configure(state="disabled", text="Conectando...")
        self.lbl_smtp_status.configure(text="Tentando...", text_color="gray")
        self.disable_sogo_inputs()

        def check():
            try:
                with smtplib.SMTP(host, int(port), timeout=10) as s:
                    if self.use_tls_var.get():
                        s.starttls()
                    s.login(user, pw)
                self.lbl_smtp_status.configure(text="✔ Conectado!", text_color="green")
                self.enable_sogo_inputs()
            except smtplib.SMTPAuthenticationError:
                self.lbl_smtp_status.configure(text="✖ Autenticação falhou.", text_color="red")
            except Exception:
                self.lbl_smtp_status.configure(text="✖ Falha na conexão.", text_color="red")
            finally:
                self.btn_test_smtp.configure(state="normal", text="🔌  Testar Conexão")

        threading.Thread(target=check, daemon=True).start()

    def disable_sogo_inputs(self):
        self.sogo_title.configure(text_color="gray")
        self.sogo_user.configure(state="disabled")
        self.sogo_pass.configure(state="disabled")
        self.sogo_hint.configure(text="🔒  Conecte o SMTP Limitless primeiro para liberar.", text_color="gray")

    def enable_sogo_inputs(self):
        self.sogo_title.configure(text_color=["black", "white"])
        self.sogo_user.configure(state="normal")
        self.sogo_pass.configure(state="normal")
        self.sogo_hint.configure(text="🔓  Liberado. Senha Sogo é opcional.", text_color="green")

    def toggle_single_dest(self):
        self.single_email_entry.configure(state="normal" if self.single_dest_var.get() else "disabled")

    # ── Ações de Extração ──────────────────────────────────────────────────

    def load_spreadsheet(self):
        fp = filedialog.askopenfilename(title="Planilha ou CSV",
                                        filetypes=[("Planilha/CSV", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
        if fp:
            self._add_contacts(extract_from_excel(fp))

    def load_pdf(self):
        fp = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("PDF", "*.pdf")])
        if fp:
            self._add_contacts(extract_from_pdf(fp))

    def load_txt(self):
        fp = filedialog.askopenfilename(title="Arquivo de Texto",
                                        filetypes=[("Texto", "*.txt"), ("Todos", "*.*")])
        if not fp:
            return
        try:
            with open(fp, "r", encoding="utf-8", errors="ignore") as f:
                self._add_contacts(extract_from_text(f.read()))
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def parse_manual_input(self):
        text = self.manual_paste_box.get("0.0", "end").strip()
        if not text:
            messagebox.showwarning("Aviso", "A área de cola está vazia.")
            return
        new = extract_from_text(text)
        if not new:
            messagebox.showwarning("Nada Encontrado", "Nenhum e-mail válido encontrado.")
            return
        added = self._add_contacts(new)
        messagebox.showinfo("Processado", f"✔  {added} novo(s) e-mail(s) adicionado(s).")

    def clear_contacts(self):
        if messagebox.askyesno("Confirmar", "Limpar toda a lista de contatos?"):
            self.extracted_contacts = []
            self._update_contact_view()

    def _add_contacts(self, new_contacts):
        seen = {c['email'] for c in self.extracted_contacts}
        added = 0
        for nc in new_contacts:
            if nc['email'] not in seen:
                self.extracted_contacts.append(nc)
                seen.add(nc['email'])
                added += 1
        self._update_contact_view()
        return added

    def _update_contact_view(self):
        self.contact_textbox.configure(state="normal")
        self.contact_textbox.delete("0.0", "end")
        count = len(self.extracted_contacts)
        if count == 0:
            self.contact_textbox.insert("0.0", "Nenhum contato carregado ainda.")
        else:
            lines = []
            for c in self.extracted_contacts:
                prefix = f"Nome: {c['nome']} | " if c['nome'] else ""
                lines.append(f"{prefix}Email: {c['email']}")
            self.contact_textbox.insert("0.0", "\n".join(lines))
        self.lbl_total_contacts.configure(text=f"Total Extraído: {count}")
        self.contact_textbox.configure(state="disabled")

    # ── Ações de Mídia / Anexos ────────────────────────────────────────────

    def load_attachments(self):
        files = filedialog.askopenfilenames(title="Selecione os Anexos")
        if files:
            self.attachments = list(files)
            self.lbl_attachments.configure(text=f"{len(self.attachments)} anexo(s)", text_color="green")

    def load_inline_images(self):
        files = filedialog.askopenfilenames(title="Imagens para o Corpo",
                                             filetypes=[("Imagens", "*.jpg *.jpeg *.png *.gif"), ("Todos", "*.*")])
        if files:
            self.inline_images = list(files)
            self._update_media_label()

    def load_footer_image(self):
        f = filedialog.askopenfilename(title="Imagem de Rodapé",
                                       filetypes=[("Imagens", "*.jpg *.jpeg *.png *.gif"), ("Todos", "*.*")])
        if f:
            self.footer_image = f
            self._update_media_label()

    def _update_media_label(self):
        parts = []
        if self.inline_images:
            parts.append(f"{len(self.inline_images)} img(s) corpo")
        if self.footer_image:
            parts.append("rodapé fixado")
        self.lbl_inline_imgs.configure(text="  ".join(parts))

    def open_attachment_manager(self):
        win = ctk.CTkToplevel(self)
        win.title("Gerenciar Mídias")
        win.geometry("500x420")
        win.attributes('-topmost', True)
        sf = ctk.CTkScrollableFrame(win)
        sf.pack(fill="both", expand=True, padx=10, pady=10)

        def refresh():
            for w in sf.winfo_children():
                w.destroy()
            if not self.attachments and not self.inline_images and not self.footer_image:
                ctk.CTkLabel(sf, text="Nenhuma mídia anexada.").pack(pady=20)
                return

            def row(name, on_rm):
                r = ctk.CTkFrame(sf, fg_color="transparent")
                r.pack(fill="x", pady=2)
                ctk.CTkLabel(r, text=os.path.basename(name)).pack(side="left")
                ctk.CTkButton(r, text="Remover", width=70, fg_color="red",
                              command=on_rm).pack(side="right")

            if self.attachments:
                ctk.CTkLabel(sf, text="Anexos:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", pady=(10, 4))
                for f in list(self.attachments):
                    def rm(x=f):
                        self.attachments.remove(x)
                        self.lbl_attachments.configure(text=f"{len(self.attachments)} anexo(s)")
                        refresh()
                    row(f, rm)

            if self.inline_images:
                ctk.CTkLabel(sf, text="Imagens do Corpo:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", pady=(10, 4))
                for f in list(self.inline_images):
                    def rm(x=f):
                        self.inline_images.remove(x)
                        self._update_media_label()
                        refresh()
                    row(f, rm)

            if self.footer_image:
                ctk.CTkLabel(sf, text="Rodapé:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", pady=(10, 4))
                def rm():
                    self.footer_image = None
                    self._update_media_label()
                    refresh()
                row(self.footer_image, rm)

        refresh()

    # ── Log ───────────────────────────────────────────────────────────────

    def print_log(self, msg):
        self.log_textbox.configure(state="normal")
        self.log_textbox.insert("end", msg + "\n")
        self.log_textbox.see("end")
        self.log_textbox.configure(state="disabled")

    # ── Disparo ────────────────────────────────────────────────────────────

    def start_dispatch(self):
        if self.single_dest_var.get():
            em = self.single_email_entry.get().strip()
            if not em or "@" not in em:
                messagebox.showerror("Erro", "Digite um e-mail de destinatário válido.")
                return
            contacts = [{"email": em, "nome": ""}]
        else:
            contacts = self.extracted_contacts
            if not contacts:
                messagebox.showerror("Erro", "Nenhum contato extraído. Use a aba Extração ou marque Destinatário Único.")
                return

        subject = self.email_subject.get()
        body    = self.email_body.get("0.0", "end").strip()
        if not subject or not body:
            messagebox.showerror("Erro", "Assunto e corpo não podem estar vazios.")
            return

        threading.Thread(target=self._dispatch_loop, args=(subject, body, contacts), daemon=True).start()

    def _dispatch_loop(self, subject, body, contacts):
        self.btn_start.configure(state="disabled", text="ENVIANDO...")
        tot = len(contacts); ok_n = 0; fail_n = 0
        self.print_log("─── Iniciando Automação ───")

        cc  = self.cc_entry.get().strip()
        bcc = self.bcc_entry.get().strip()

        for idx, contact in enumerate(contacts):
            email = contact['email']
            name  = contact.get('nome', '')
            is_pe = email.lower().endswith(".pe.gov.br")

            sender = EmailSender(
                use_sogo=is_pe,
                gmail_user=self.gmail_user.get().strip(),
                gmail_app_password=self.gmail_pass.get().strip(),
                sogo_user=self.sogo_user.get().strip(),
                sogo_password=self.sogo_pass.get().strip(),
                sender_name=self.sender_name_entry.get().strip(),
                reply_to=self.reply_to_entry.get().strip(),
                limitless_user=self.limitless_user.get().strip(),
                limitless_password=self.limitless_pass.get().strip(),
                smtp_host=self.smtp_host_entry.get().strip(),
                smtp_port=self.smtp_port_entry.get().strip(),
                use_tls=self.use_tls_var.get(),
                save_to_sent=self.save_to_sent_var.get(),
                imap_sogo_host=self.imap_host_entry.get().strip(),
                imap_sogo_port=self.imap_port_entry.get().strip(),
                imap_sogo_ssl=self.imap_ssl_var.get(),
            )

            rota = "Sogo Institucional" if is_pe else "Gmail Externo"
            self.print_log(f"[{idx+1}/{tot}] {email}  →  {rota}")

            success, msg = sender.send_email(
                to_email=email, subject=subject, body_template=body, name=name,
                attachments=self.attachments, inline_images=self.inline_images,
                footer_image=self.footer_image, cc=cc, bcc=bcc,
            )

            if success:
                ok_n += 1;   self.print_log("  ✔ Enviado")
            else:
                fail_n += 1; self.print_log(f"  ✖ Falha: {msg}")

            self.progressbar.set(float(idx + 1) / tot)

        self.print_log(f"─── Finalizado  |  Total: {tot}  Sucesso: {ok_n}  Falhas: {fail_n} ───")
        self.btn_start.configure(state="normal", text="▶  INICIAR DISPARO AUTOMÁTICO")
        messagebox.showinfo("Concluído", f"Envio finalizado!\nSucesso: {ok_n}\nFalhas: {fail_n}")


if __name__ == "__main__":
    app = AutoMailApp()
    app.mainloop()
