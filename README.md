# AutoMail ATI-PE

**AutoMail ATI-PE** é uma aplicação desktop desenvolvida em Python com a biblioteca **CustomTkinter**. O objetivo do sistema é facilitar e automatizar o disparo em massa de e-mails, personalizando as mensagens e realizando o roteamento inteligente entre servidores institucionais (Sogo) e servidores externos (Gmail), garantindo que a comunicação oficial do Estado seja feita de maneira confiável.

## 🚀 Funcionalidades

- **Roteamento Inteligente (Smart Routing)**:
  - O sistema lê o e-mail de destino e decide automaticamente qual servidor SMTP utilizar.
  - E-mails terminados em `.pe.gov.br` são roteados de forma forçada pelo servidor institucional Sogo (autenticado por uma via de Gateway Limitless).
  - Outros domínios externos (`@gmail.com`, `@hotmail.com`, etc.) são enviados através da conta do Gmail configurada utilizando uma Senha de Aplicativo.
- **Extração Flexível de Contatos**: Extrai as colunas `Nome` e `Email` instantaneamente através de planilhas (`.xlsx`, `.csv`) ou varreduras em documentos `.pdf`.
- **E-mails Dinâmicos e Personalizáveis**: Componha mensagens personalizadas em lote inserindo as variáveis `{nome}` e `{email}` no corpo do texto. Elas serão substituídas automaticamente a cada envio.
- **Gerenciamento de Anexos**: Permite a facilidade de selecionar e incluir um ou mais arquivos em anexo nos disparos.
- **Multithreading & Logs em Tempo Real**: A interface gráfica nunca congela! Os processamentos de e-mail rodam em paralelo numa Thread separada, enquanto a aplicação exibe uma barra de progresso, relatórios granulares em tempo real e um sumário consolidado de sucessos/falhas.
- **Temas**: O sistema conta com personalização Visual (Dark / Light / System).

## 📁 Estrutura de Arquivos

- `main.py`: Contém a construção da interface gráfica, navegação entre frames e orquestração dos disparos.
- `core/email_sender.py`: Lógica central de conexão e envio de e-mails (`smtplib`), cuidando das especificidades do protocolo SMTP e formatação MIME.
- `core/extractor.py`: Módulo responsável pela lógica de leitura de arquivos (Excel/PDF) e extração de contatos.
- `build.py` / `AutoMail.spec`: Scripts e especificações para build e empacotamento do programa gerando um arquivo executável standalone (Ex: via PyInstaller).

## ⚙️ Configurações Iniciais e Uso

### 1. Configurações da Conta
Na primeira aba, introduza as configurações adequadas:
- Conta Google e sua **Senha de Aplicativo** (necessário para envios fora do domínio .pe).
- Usuário Sogo (e-mail institucional original).
- Conta Limitless (As credenciais SMTP que provêm o serviço de disparo nos bastidores sem barrar os "From" addresses da conta Sogo).

### 2. Extração de Contatos
Faça o upload do documento com a base de e-mails na aba "Extração". 
- Se for **Planilha**, as colunas deverão estar preferencialmente identificáveis e o sistema mapeará tudo.
- Alternativamente, você pode selecionar **"Enviar para Destinatário Único"** na próxima tela e inibir essas listas.

### 3. Composição de Mensagens
Defina o assunto e, em seguida, o conteúdo do seu e-mail. Lembre-se, use as tags `{nome}` e `{email}` para que o sistema injete os valores da base de dados por cada disparo. Vincule anexos nesta tela, se cabível.

### 4. Disparo
Vá na área de Logs e inicie o envio. O sistema processará os disparos aplicando o roteamento inteligente descrito. Observe o terminal de logs à tela para se certificar de possíveis erros de conexão ou e-mails equivocados.

## 💻 Requisitos e Instalação (Desenvolvedores)

É sugerida a utilização de Python `3.8+` ou superior.
Requisitos comuns instaláveis via pip baseados no projeto (os definitivos podem estar num `requirements.txt`):

```bash
pip install customtkinter
```
*(Considere instalar pacotes do `extractor.py` como `pandas`, `openpyxl`, ou `PyPDF2`, caso aplicável).*

Para compilação como um binário:
```bash
python build.py
```
*(Ou através da invocação estrita usando o AutoMail.spec gerado).*
![alt text](<Tela Principal.jpeg>)
![alt text](<Tela Principal-1.jpeg>)
![alt text](<Compondo E-mails.jpeg>)
![alt text](<Log de Envios.jpeg>)
