import pandas as pd
import pdfplumber
import re

def extract_from_excel(file_path):
    """
    Extracts emails and names from Excel/CSV files.
    Tries to find columns vaguely named "email" and "nome".
    """
    try:
        if file_path.endswith('.csv'):
            df = pd.read_csv(file_path)
        else:
            df = pd.read_excel(file_path)

        contacts = []
        email_col = None
        name_col = None

        # Procura coluna de email (case insensitive e pode conter espaços)
        for col in df.columns:
            if 'email' in str(col).lower() or 'e-mail' in str(col).lower():
                email_col = col
                break
        
        # Procura coluna de nome
        for col in df.columns:
            if 'nome' in str(col).lower() or 'name' in str(col).lower():
                name_col = col
                break

        if not email_col:
            # Se não achou explicitamente, tenta buscar e-mails via RegEx em todas as células
            return extract_from_text(df.to_string())

        for index, row in df.iterrows():
            email = str(row[email_col]).strip()
            # Valida formato basico
            if '@' in email and '.' in email:
                name = str(row[name_col]).strip() if name_col and not pd.isna(row[name_col]) else ""
                contacts.append({"nome": name, "email": email})

        return contacts
    except Exception as e:
        print(f"Erro lendo planilha: {e}")
        return []

def extract_from_pdf(file_path):
    """
    Extracts raw text from PDF and feeds it into regex email extractor.
    """
    try:
        text = ""
        with pdfplumber.open(file_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
        
        return extract_from_text(text)
    except Exception as e:
        print(f"Erro lendo PDF: {e}")
        return []

def extract_from_text(text):
    """
    Finds all emails in a given string using regex.
    Names cannot be accurately inferred from plain text, so they are left blank.
    """
    # Regex robusta para e-mails
    email_pattern = r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}'
    emails_found = re.findall(email_pattern, text)
    
    # Remove duplicatas mantendo a ordem (opcional, mas bom pra não encher de spam)
    unique_emails = list(dict.fromkeys(emails_found))
    
    contacts = [{"nome": "", "email": eml} for eml in unique_emails]
    return contacts
