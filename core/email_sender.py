import smtplib
import imaplib
import time
import copy
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.utils import formataddr
import os


class EmailSender:
    def __init__(self, use_sogo=False, gmail_user="", gmail_app_password="",
                 sogo_user="", sogo_password="", sender_name="", reply_to="",
                 limitless_user="", limitless_password="",
                 smtp_host="smtp.gmail.com", smtp_port=587, use_tls=True,
                 save_to_sent=False, imap_sogo_host="", imap_sogo_port=993, imap_sogo_ssl=True):

        self.use_sogo          = use_sogo
        self.gmail_user        = gmail_user
        self.gmail_app_password = gmail_app_password
        self.sogo_user         = sogo_user
        self.sogo_password     = sogo_password
        self.sender_name       = sender_name
        self.reply_to          = reply_to
        self.smtp_server       = smtp_host
        self.smtp_port         = int(smtp_port) if smtp_port else 587
        self.use_tls           = use_tls
        self.save_to_sent      = save_to_sent
        self.imap_sogo_host    = imap_sogo_host
        self.imap_sogo_port    = int(imap_sogo_port) if imap_sogo_port else 993
        self.imap_sogo_ssl     = imap_sogo_ssl

        if use_sogo:
            self.from_identity = self.sogo_user
            if "@" not in self.from_identity:
                self.from_identity += "@pe.gov.br"
            self.auth_user     = limitless_user
            self.auth_password = limitless_password
        else:
            self.from_identity = self.gmail_user
            self.auth_user     = self.gmail_user
            self.auth_password = self.gmail_app_password

    # ── Envio principal ────────────────────────────────────────────────────

    def send_email(self, to_email, subject, body_template, name="",
                   attachments=None, inline_images=None, footer_image=None,
                   cc="", bcc=""):
        try:
            body = body_template.replace("{nome}", name if name else "")
            body = body.replace("{email}", to_email)
            # Preserva quebras de linha no HTML
            body = body.replace('\r\n', '\n').replace('\r', '\n')
            body = body.replace('\n', '<br>\n')

            msg = MIMEMultipart()
            msg['From']    = formataddr((self.sender_name, self.from_identity)) if self.sender_name else self.from_identity
            msg['To']      = to_email
            msg['Subject'] = subject
            if self.reply_to:
                msg['Reply-To'] = self.reply_to
            if cc:
                msg['Cc'] = cc
            if bcc:
                msg['Bcc'] = bcc

            # Imagens inline
            if inline_images:
                for i, filepath in enumerate(inline_images):
                    tag = f"<br><img src='cid:image_{i+1}' style='max-width:100%;height:auto;'><br>"
                    placeholder = f"{{img_{i+1}}}"
                    body = body.replace(placeholder, tag) if placeholder in body else body + tag

            # Rodapé
            if footer_image and os.path.exists(footer_image):
                body += "<br><br><img src='cid:footer_img' style='max-width:100%;height:auto;'>"

            msg.attach(MIMEText(body, 'html'))

            # Anexar imagens inline fisicamente
            if inline_images:
                for i, filepath in enumerate(inline_images):
                    if os.path.exists(filepath):
                        with open(filepath, "rb") as f:
                            part = MIMEImage(f.read())
                        part.add_header('Content-ID', f'<image_{i+1}>')
                        part.add_header('Content-Disposition', 'inline')
                        msg.attach(part)

            # Anexar rodapé fisicamente
            if footer_image and os.path.exists(footer_image):
                with open(footer_image, "rb") as f:
                    fp = MIMEImage(f.read())
                fp.add_header('Content-ID', '<footer_img>')
                fp.add_header('Content-Disposition', 'inline')
                msg.attach(fp)

            # Arquivos anexos
            if attachments:
                for filepath in attachments:
                    if os.path.exists(filepath):
                        with open(filepath, "rb") as f:
                            part = MIMEApplication(f.read(), Name=os.path.basename(filepath))
                        part['Content-Disposition'] = f'attachment; filename="{os.path.basename(filepath)}"'
                        msg.attach(part)

            # Enviar via SMTP
            with smtplib.SMTP(self.smtp_server, self.smtp_port, timeout=20) as server:
                if self.use_tls:
                    server.starttls()
                server.login(self.auth_user, self.auth_password)
                server.send_message(msg)

            # Salvar em Enviados via IMAP
            if self.save_to_sent:
                self._save_to_sent(msg)

            return True, "Enviado com sucesso"

        except smtplib.SMTPAuthenticationError:
            return False, "Erro de Autenticação — verifique e-mail e senha."
        except TimeoutError:
            return False, f"Timeout ao conectar em {self.smtp_server}:{self.smtp_port}"
        except Exception as e:
            if "getaddrinfo failed" in str(e):
                return False, f"Servidor não encontrado: '{self.smtp_server}'. Verifique a digitação ou VPN."
            return False, str(e)

    # ── IMAP: salvar em Enviados ───────────────────────────────────────────

    def _save_to_sent(self, msg):
        # Copia limpa do msg para salvar (sem modificar o original)
        msg_copy = copy.deepcopy(msg)
        raw = msg_copy.as_bytes()
        ts  = imaplib.Time2Internaldate(time.time())

        if self.use_sogo:
            self._imap_append(
                host=self.imap_sogo_host,
                port=self.imap_sogo_port,
                ssl=self.imap_sogo_ssl,
                user=self.sogo_user if "@" in (self.sogo_user or "") else (self.sogo_user or "") + "@pe.gov.br",
                password=self.sogo_password,
                raw=raw,
                ts=ts,
                folders=["Sent", "INBOX.Sent", "Enviados", "Sent Items"],
            )
        else:
            self._imap_append(
                host="imap.gmail.com",
                port=993,
                ssl=True,
                user=self.gmail_user,
                password=self.gmail_app_password,
                raw=raw,
                ts=ts,
                folders=["[Gmail]/Sent Mail", "[Gmail]/E-mails enviados", "Sent"],
            )

    def _imap_append(self, host, port, ssl, user, password, raw, ts, folders):
        if not host or not user or not password:
            return
        try:
            conn = imaplib.IMAP4_SSL(host, port) if ssl else imaplib.IMAP4(host, port)
            conn.login(user, password)
            for folder in folders:
                try:
                    status, _ = conn.select(folder)
                    if status == "OK":
                        conn.append(folder, r'\Seen', ts, raw)
                        break
                except Exception:
                    continue
            conn.logout()
        except Exception as e:
            print(f"[IMAP] Não foi possível salvar em Enviados: {e}")
