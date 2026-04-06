import subprocess
import os

print("Construindo o executável com PyInstaller...")
print("Pode demorar um pouco...\n")

# Ajuste para incluir o customtkinter
try:
    import customtkinter
    ctk_path = os.path.dirname(customtkinter.__file__)
except ImportError:
    print("ERRO: customtkinter não encontrado. Instale as dependências primeiro.")
    exit(1)

command = [
    "python",
    "-m",
    "PyInstaller",
    "--noconfirm",
    "--onedir",
    "--windowed", # Nao abre console no fundo
    "--name", "AutoMail",
    f"--add-data={ctk_path};customtkinter/",
    "main.py"
]

subprocess.run(command)

print("\nConcluído! O executável está na pasta 'dist/AutoMail'.")
