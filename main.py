import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
from core.email_sender import EmailSender
from core.extractor import extract_from_excel, extract_from_pdf
import os

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

class AutoMailApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("AutoMail ATI-PE")
        self.geometry("900x650")
        
        # Variáveis de Estado
        self.extracted_contacts = []
        self.attachments = []
        
        # Grid Layout Principal
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Menu Lateral
        self.sidebar_frame = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(5, weight=1)

        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="AutoMail\nATI-PE", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))

        self.btn_config = ctk.CTkButton(self.sidebar_frame, text="Configurações Conta", command=lambda: self.select_frame("config"))
        self.btn_config.grid(row=1, column=0, padx=20, pady=10)

        self.btn_extract = ctk.CTkButton(self.sidebar_frame, text="Extração de Dados", command=lambda: self.select_frame("extract"))
        self.btn_extract.grid(row=2, column=0, padx=20, pady=10)

        self.btn_compose = ctk.CTkButton(self.sidebar_frame, text="Compor Email", command=lambda: self.select_frame("compose"))
        self.btn_compose.grid(row=3, column=0, padx=20, pady=10)
        
        self.btn_logs = ctk.CTkButton(self.sidebar_frame, text="Logs & Envio", command=lambda: self.select_frame("logs"))
        self.btn_logs.grid(row=4, column=0, padx=20, pady=10)

        self.appearance_mode_label = ctk.CTkLabel(self.sidebar_frame, text="Aparência:", anchor="w")
        self.appearance_mode_label.grid(row=6, column=0, padx=20, pady=(10, 0))
        self.appearance_mode_optionemenu = ctk.CTkOptionMenu(self.sidebar_frame, values=["Light", "Dark", "System"], command=self.change_appearance_mode_event)
        self.appearance_mode_optionemenu.grid(row=7, column=0, padx=20, pady=(10, 20))

        # --- Frames das seções ---
        self.config_frame = self.create_config_frame()
        self.extract_frame = self.create_extract_frame()
        self.compose_frame = self.create_compose_frame()
        self.logs_frame = self.create_logs_frame()

        # Iniciar no Config
        self.select_frame("config")

    def select_frame(self, frame_name):
        self.config_frame.grid_forget()
        self.extract_frame.grid_forget()
        self.compose_frame.grid_forget()
        self.logs_frame.grid_forget()

        if frame_name == "config":
            self.config_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        elif frame_name == "extract":
            self.extract_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        elif frame_name == "compose":
            self.compose_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        elif frame_name == "logs":
            self.logs_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")

    def change_appearance_mode_event(self, new_appearance_mode: str):
        ctk.set_appearance_mode(new_appearance_mode)

    # --- Criação das TELAS (Frames) ---

    def create_config_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10)
        frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(frame, text="Configuração das Contas (SMTP)", font=ctk.CTkFont(size=24, weight="bold")).grid(row=0, column=0, pady=15, sticky="w", padx=20)
        
        # Config Gmail
        ctk.CTkLabel(frame, text="1. Conta Gmail (Para e-mails externos)", font=ctk.CTkFont(weight="bold")).grid(row=1, column=0, sticky="w", padx=20, pady=(15,0))
        self.gmail_user = ctk.CTkEntry(frame, placeholder_text="Seu E-mail (@gmail.com)", width=350)
        self.gmail_user.grid(row=2, column=0, padx=20, pady=5, sticky="w")
        
        self.gmail_pass = ctk.CTkEntry(frame, placeholder_text="Senha de Aplicativo (16 letras)", show="*", width=350)
        self.gmail_pass.grid(row=3, column=0, padx=20, pady=5, sticky="w")
        
        ctk.CTkLabel(frame, text="ℹ️ É necessário gerar 'Senha de APP' nas configurações do Google.", font=ctk.CTkFont(size=11, slant="italic")).grid(row=4, column=0, sticky="w", padx=20)

        # Config Sogo/Expresso
        ctk.CTkLabel(frame, text="2. Conta Institucional Sogo (.pe.gov.br)", font=ctk.CTkFont(weight="bold")).grid(row=5, column=0, sticky="w", padx=20, pady=(15,0))
        self.sogo_user = ctk.CTkEntry(frame, placeholder_text="Seu E-mail Institucional Sogo", width=350)
        self.sogo_user.grid(row=6, column=0, padx=20, pady=5, sticky="w")
        
        self.sogo_pass = ctk.CTkEntry(frame, placeholder_text="Senha Institucional (Opcional)", show="*", width=350)
        self.sogo_pass.grid(row=7, column=0, padx=20, pady=5, sticky="w")
        
        ctk.CTkLabel(frame, text="ℹ️ Você pode deixar a senha em branco se for autenticar pelo Limitless.", font=ctk.CTkFont(size=11, slant="italic")).grid(row=8, column=0, sticky="w", padx=20)

        # Config Limitless
        ctk.CTkLabel(frame, text="↳ Conta SMTP Dedicada para Servidor", text_color="gray", font=ctk.CTkFont(size=12, weight="bold")).grid(row=9, column=0, sticky="w", padx=20, pady=(10,0))
        self.limitless_user = ctk.CTkEntry(frame, placeholder_text="Usuário SMTP Limitless (Ex: eptidg@gmail.com)", width=350)
        self.limitless_user.grid(row=10, column=0, padx=20, pady=5, sticky="w")
        
        self.limitless_pass = ctk.CTkEntry(frame, placeholder_text="Senha do SMTP Limitless (Ex: epti2019)", show="*", width=350)
        self.limitless_pass.grid(row=11, column=0, padx=20, pady=5, sticky="w")
        
        ctk.CTkLabel(frame, text="ℹ️ Estas credenciais irão autenticar todos os e-mails institucionais enviados.", font=ctk.CTkFont(size=11, slant="italic"), text_color="gray").grid(row=12, column=0, sticky="w", padx=20)

        return frame

    def create_extract_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10)
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(frame, text="Extração de Contatos", font=ctk.CTkFont(size=24, weight="bold")).grid(row=0, column=0, pady=20, sticky="w", padx=20)
        
        btn_frame = ctk.CTkFrame(frame, fg_color="transparent")
        btn_frame.grid(row=1, column=0, sticky="ew", padx=20)
        
        ctk.CTkButton(btn_frame, text="Selecionar Planilha (.xlsx, .csv)", command=self.load_spreadsheet).grid(row=0, column=0, padx=5)
        ctk.CTkButton(btn_frame, text="Selecionar PDF (.pdf)", command=self.load_pdf).grid(row=0, column=1, padx=5)

        # Lista de Contatos
        self.contact_textbox = ctk.CTkTextbox(frame, width=500)
        self.contact_textbox.grid(row=2, column=0, padx=20, pady=10, sticky="nsew")
        self.contact_textbox.insert("0.0", "Nenhum arquivo carregado.\nNa extração, busque por colunas 'Nome' e 'Email' em planilhas, ou faça uma varredura geral.")
        self.contact_textbox.configure(state="disabled")

        self.lbl_total_contacts = ctk.CTkLabel(frame, text="Total Extraído: 0", font=ctk.CTkFont(weight="bold"))
        self.lbl_total_contacts.grid(row=3, column=0, sticky="w", padx=20, pady=10)

        return frame

    def create_compose_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10)
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(5, weight=1)

        ctk.CTkLabel(frame, text="Compor E-mail e Destinatário", font=ctk.CTkFont(size=24, weight="bold")).grid(row=0, column=0, pady=20, sticky="w", padx=20)

        # Destinatário Único vs Em Massa
        dest_frame = ctk.CTkFrame(frame, fg_color="transparent")
        dest_frame.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 10))
        
        self.single_dest_var = ctk.BooleanVar(value=False)
        self.chk_single_dest = ctk.CTkCheckBox(dest_frame, text="Enviar para Destinatário Único (ignorar extração)", variable=self.single_dest_var, command=self.toggle_single_dest)
        self.chk_single_dest.grid(row=0, column=0, sticky="w")
        
        self.single_email_entry = ctk.CTkEntry(dest_frame, width=300, placeholder_text="E-mail do recptor...", state="disabled")
        self.single_email_entry.grid(row=0, column=1, padx=10)

        # Controls superiores
        top_frame = ctk.CTkFrame(frame, fg_color="transparent")
        top_frame.grid(row=2, column=0, sticky="ew", padx=20)
        
        ctk.CTkLabel(top_frame, text="Assunto:").grid(row=0, column=0, sticky="w", pady=5)
        self.email_subject = ctk.CTkEntry(top_frame, width=400, placeholder_text="Digite o assunto aqui...")
        self.email_subject.grid(row=0, column=1, sticky="w", padx=10, pady=5)

        # Botão de anexos
        ctk.CTkButton(top_frame, text="Adicionar Anexo(s)", width=150, command=self.load_attachments).grid(row=0, column=2, padx=10)

        # Label dos anexos carregados
        self.lbl_attachments = ctk.CTkLabel(top_frame, text="0 Anexos carregados.", text_color="gray")
        self.lbl_attachments.grid(row=1, column=1, sticky="w", padx=10)

        # Corpo do email
        ctk.CTkLabel(frame, text="Mensagem (Voce pode usar {nome} e {email} no texto):").grid(row=3, column=0, sticky="sw", padx=20, pady=(20,0))
        self.email_body = ctk.CTkTextbox(frame)
        self.email_body.grid(row=4, column=0, padx=20, pady=10, sticky="nsew")
        
        default_msg = "Olá {nome},\n\nEste é um e-mail automático enviado para {email} pelo sistema AutoMail.\n\nAtenciosamente,\nEquipe ATI-PE"
        self.email_body.insert("0.0", default_msg)

        return frame

    def create_logs_frame(self):
        frame = ctk.CTkFrame(self, corner_radius=10)
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(3, weight=1)

        ctk.CTkLabel(frame, text="Status e Disparo de E-mails", font=ctk.CTkFont(size=24, weight="bold")).grid(row=0, column=0, pady=20, sticky="w", padx=20)

        # Preferência de Roteamento
        route_frame = ctk.CTkFrame(frame)
        route_frame.grid(row=1, column=0, sticky="ew", padx=20, pady=10)
        
        ctk.CTkLabel(route_frame, text="Regras de Envio Ativadas:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=10, pady=10)
        ctk.CTkLabel(route_frame, text="▸ Domínios terminados em '.pe.gov.br' forçam uso da Conta Institucional Sogo.\n▸ Outros domínios (@gmail, @hotmail) forçam uso do Gmail.", text_color="gray").grid(row=0, column=1, padx=10, pady=10)

        self.btn_start = ctk.CTkButton(frame, text="▶ INICIAR DISPARO AUTOMÁTICO", fg_color="green", hover_color="darkgreen", height=40, font=ctk.CTkFont(weight="bold"), command=self.start_dispatch)
        self.btn_start.grid(row=2, column=0, pady=15, padx=20, sticky="ew")

        # Texto do log
        self.log_textbox = ctk.CTkTextbox(frame)
        self.log_textbox.grid(row=3, column=0, padx=20, pady=10, sticky="nsew")
        self.log_textbox.configure(state="disabled")
        
        self.progressbar = ctk.CTkProgressBar(frame)
        self.progressbar.grid(row=4, column=0, padx=20, pady=(0, 20), sticky="ew")
        self.progressbar.set(0)

        return frame

    # --- Lógica de Ações ---

    def toggle_single_dest(self):
        if self.single_dest_var.get():
            self.single_email_entry.configure(state="normal")
        else:
            self.single_email_entry.configure(state="disabled")

    def load_spreadsheet(self):
        file_path = filedialog.askopenfilename(title="Selecione a Planilha", filetypes=[("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv")])
        if file_path:
            self.extracted_contacts = extract_from_excel(file_path)
            self._update_contact_view()

    def load_pdf(self):
        file_path = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("PDF files", "*.pdf")])
        if file_path:
            self.extracted_contacts = extract_from_pdf(file_path)
            self._update_contact_view()

    def load_attachments(self):
        files = filedialog.askopenfilenames(title="Selecione os Arquivos a Anexar")
        if files:
            self.attachments = list(files)
            self.lbl_attachments.configure(text=f"{len(self.attachments)} anexo(s) carregado(s).", text_color="green")

    def _update_contact_view(self):
        self.contact_textbox.configure(state="normal")
        self.contact_textbox.delete("0.0", "end")
        
        count = len(self.extracted_contacts)
        if count == 0:
            self.contact_textbox.insert("0.0", "Nenhum email válido encontrado no arquivo.")
        else:
            txt = ""
            for c in self.extracted_contacts:
                name_str = f"Nome: {c['nome']} | " if c['nome'] else ""
                txt += f"{name_str}Email: {c['email']}\n"
            self.contact_textbox.insert("0.0", txt)
            
        self.lbl_total_contacts.configure(text=f"Total Extratído: {count}")
        self.contact_textbox.configure(state="disabled")

    def print_log(self, msg):
        self.log_textbox.configure(state="normal")
        self.log_textbox.insert("end", msg + "\n")
        self.log_textbox.see("end")
        self.log_textbox.configure(state="disabled")

    def start_dispatch(self):
        # Determine contacts to send
        contacts_to_send = []
        if self.single_dest_var.get():
            single_eml = self.single_email_entry.get().strip()
            if not single_eml or "@" not in single_eml:
                messagebox.showerror("Erro", "Por favor digite um e-mail de destinatário válido.")
                return
            contacts_to_send = [{"email": single_eml, "nome": ""}]
        else:
            contacts_to_send = self.extracted_contacts
            if not contacts_to_send:
                messagebox.showerror("Erro", "Nenhum contato extraído. Vá na aba 'Extração' primeiro ou marque 'Destinatário Único'.")
                return

        subject = self.email_subject.get()
        body = self.email_body.get("0.0", "end").strip()

        if not subject or not body:
            messagebox.showerror("Erro", "O assunto e o corpo do e-mail não podem estar vazios.")
            return

        # Roda o processamento em Thread pra não travar a GUI
        threading.Thread(target=self._dispatch_loop, args=(subject, body, contacts_to_send), daemon=True).start()

    def _dispatch_loop(self, subject, body, contacts_to_send):
        self.btn_start.configure(state="disabled", text="ENVIANDO...")
        
        tot = len(contacts_to_send)
        sucessos = 0
        falhas = 0

        self.print_log("--- Iniciando a Automacao ---")

        for idx, contact in enumerate(contacts_to_send):
            email = contact['email']
            name = contact.get('nome', '')
            
            # Lógica de Roteamento (Regra Sogo x Regra Gmail)
            is_pe_gov = email.lower().endswith(".pe.gov.br")
            
            sender = EmailSender(
                use_sogo=is_pe_gov,
                gmail_user=self.gmail_user.get().strip(),
                gmail_app_password=self.gmail_pass.get().strip(),
                sogo_user=self.sogo_user.get().strip(),
                sogo_password=self.sogo_pass.get().strip(),
                sender_name="Gestão do Transporte EPTI",
                reply_to="eptidg@gmail.com",
                limitless_user=self.limitless_user.get().strip(),
                limitless_password=self.limitless_pass.get().strip()
            )

            service_name = "Institucional Sogo (via Gmail Limitless)" if is_pe_gov else "Gmail Externo"
            self.print_log(f"[{idx+1}/{tot}] Enviando p/ {email} usando {service_name}...")

            ok, msg = sender.send_email(
                to_email=email,
                subject=subject,
                body_template=body,
                name=name,
                attachments=self.attachments
            )

            if ok:
                sucessos += 1
                self.print_log(f"  > SUCESSO")
            else:
                falhas += 1
                self.print_log(f"  > FALHA: {msg}")

            # Update progress bar
            self.progressbar.set(float(idx+1)/tot)

        self.print_log("--- Finalizado ---")
        self.print_log(f"Total: {tot} | Sucesso: {sucessos} | Falhas: {falhas}")
        
        self.btn_start.configure(state="normal", text="▶ INICIAR DISPARO AUTOMÁTICO")
        messagebox.showinfo("Concluído", f"Envio finalizado!\nSucesso: {sucessos}\nFalhas: {falhas}")

if __name__ == "__main__":
    app = AutoMailApp()
    app.mainloop()
