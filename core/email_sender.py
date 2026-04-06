import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.utils import formataddr
import os

class EmailSender:
    def __init__(self, use_sogo=False, gmail_user="", gmail_app_password="", sogo_user="", sogo_password="", sender_name="", reply_to="", limitless_user="", limitless_password=""):
        self.use_sogo = use_sogo
        self.gmail_user = gmail_user
        self.gmail_app_password = gmail_app_password
        self.sogo_user = sogo_user
        self.sogo_password = sogo_password
        self.sender_name = sender_name
        self.reply_to = reply_to
        
        # O Host do SMTP e a Porta são fixos do servidor Gmail que será usado como Limitless
        self.smtp_server = "smtp.gmail.com"
        self.smtp_port = 587
        
        if use_sogo:
            # Para o fluxo Institucional:
            # O remetente do e-mail (From) será a conta Sogo digitada
            self.from_identity = self.sogo_user
            
            # A autenticação no SMTP ocorrerá usando a conta totalmente separada (Limitless)
            self.auth_user = limitless_user
            self.auth_password = limitless_password
        else:
            # Para o fluxo do Gmail, o remetente e a autenticação usam as mesmas credenciais do Gmail
            self.from_identity = self.gmail_user
            self.auth_user = self.gmail_user
            self.auth_password = self.gmail_app_password

    def send_email(self, to_email, subject, body_template, name="", attachments=None):
        """
        Sends an email, replacing {nome} and {email} in the template.
        """
        try:
            # Substituir as variáveis no template
            body = body_template.replace("{nome}", name if name else "")
            body = body.replace("{email}", to_email)

            msg = MIMEMultipart()
            
            # Formatar o campo From com Nome e Email usando a "from_identity" respectiva (Sogo ou Gmail)
            if self.sender_name:
                msg['From'] = formataddr((self.sender_name, self.from_identity))
            else:
                msg['From'] = self.from_identity
                
            msg['To'] = to_email
            msg['Subject'] = subject
            
            # Adicionar Reply-To se fornecido
            if self.reply_to:
                msg['Reply-To'] = self.reply_to

            msg.attach(MIMEText(body, 'html'))

            # Anexar arquivos, se houver
            if attachments:
                for filepath in attachments:
                    if os.path.exists(filepath):
                        with open(filepath, "rb") as file:
                            part = MIMEApplication(file.read(), Name=os.path.basename(filepath))
                        part['Content-Disposition'] = f'attachment; filename="{os.path.basename(filepath)}"'
                        msg.attach(part)
                    else:
                        print(f"Aviso: Anexo não encontrado: {filepath}")

            # Conectar e enviar com STARTTLS explícito na porta 587 e usando "auth_user" ("limitless") para conectar no sistema de trás
            with smtplib.SMTP(self.smtp_server, self.smtp_port) as server:
                server.starttls()
                server.login(self.auth_user, self.auth_password)
                server.send_message(msg)
            
            return True, "Enviado com sucesso"
            
        except smtplib.SMTPAuthenticationError:
            return False, "Erro de Autenticação. Verifique e-mail e senha."
        except TimeoutError:
            return False, f"Timeout: não foi possível conectar a {self.smtp_server}:{self.smtp_port}"
        except Exception as e:
            if "getaddrinfo failed" in str(e):
                return False, f"Servidor não encontrado: '{self.smtp_server}'. Verifique a digitação ou VPN."
            return False, f"Erro: {str(e)}"
