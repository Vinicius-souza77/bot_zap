"""Menu do robô. Abra pelo arquivo ABRIR ROBO.bat."""
import os
import shutil
import subprocess
import sys

PASTA = os.path.dirname(os.path.abspath(__file__))
ENV = os.path.join(PASTA, ".env")
SCRIPTS = {"1": "extrair_grupo.py", "3": "disparo_desktop.py", "4": "criar_grupo.py"}

MENU = """
==========================================
           ROBÔ DO WHATSAPP
==========================================

  1 - Pegar os números de um grupo
      (abra o grupo no WhatsApp antes)

  2 - Configurar o envio
      (mensagem, foto, lista, número)

  3 - Enviar mensagens
      (mostra um resumo e pede confirmação)

  4 - Montar um grupo com uma planilha
      (o robô seleciona as pessoas, você confere e cria)

  0 - Sair
"""


def rodar(script):
    """Roda em um processo novo, para ler sempre a configuração recém-salva."""
    processo = subprocess.Popen([sys.executable, os.path.join(PASTA, script)])
    while True:
        try:
            processo.wait()
            break
        except KeyboardInterrupt:
            continue  # Ctrl+C: o script termina de salvar o histórico sozinho


def configurar():
    print("\nSalve (Ctrl+S) e feche o Bloco de Notas para voltar ao menu.")
    subprocess.run(["notepad", ENV])


def main():
    if not os.path.exists(ENV):
        shutil.copy(os.path.join(PASTA, ".env.example"), ENV)
    while True:
        os.system("cls")
        print(MENU)
        opcao = input("Digite o número da opção e aperte Enter: ").strip()
        if opcao == "0":
            return
        if opcao == "2":
            configurar()
        elif opcao in SCRIPTS:
            os.system("cls")
            rodar(SCRIPTS[opcao])
            input("\nAperte Enter para voltar ao menu.")


if __name__ == "__main__":
    try:
        main()
    except (KeyboardInterrupt, EOFError):
        pass
