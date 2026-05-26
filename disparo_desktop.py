import pandas as pd
import pyautogui
import time
import webbrowser
import urllib.parse
import sqlite3
import os

# ==========================================
# ZONA DE CONFIGURAÇÃO (HARDCODE)
# ==========================================

# Altere o texto abaixo. Use {nome} exatamente assim para que o robô troque pelo nome do cliente.
MENSAGEM_TEMPLATE = """Opa, tudo certo??"""

NOME_BANCO_DADOS = "controle_disparos.db"

# ==========================================

pyautogui.FAILSAFE = True

def init_db():
    """Cria a tabela de logs caso não exista para evitar envios duplicados."""
    conn = sqlite3.connect(NOME_BANCO_DADOS)
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS envios_log (
            telefone TEXT PRIMARY KEY,
            data_envio TEXT
        )
    ''')
    conn.commit()
    conn.close()

def ja_enviado(telefone):
    """Consulta se o número já recebeu a mensagem."""
    conn = sqlite3.connect(NOME_BANCO_DADOS)
    cursor = conn.cursor()
    cursor.execute('SELECT 1 FROM envios_log WHERE telefone = ?', (telefone,))
    resultado = cursor.fetchone()
    conn.close()
    return resultado is not None

def registrar_envio(telefone):
    """Grava o número no banco após o envio."""
    conn = sqlite3.connect(NOME_BANCO_DADOS)
    cursor = conn.cursor()
    cursor.execute('INSERT INTO envios_log (telefone, data_envio) VALUES (?, datetime("now", "localtime"))', (telefone,))
    conn.commit()
    conn.close()

def limpar_telefone(telefone):
    """Limpa o número e garante o DDI 55."""
    num = str(telefone).replace(" ", "").replace("-", "").replace("+", "")
    if num == "nan" or num == "None" or not num:
        return None
    if not num.startswith("55"):
        num = f"55{num}"
    return num

def disparar_campanha(planilha_path):
    init_db()
    
    print(f"Lendo planilha: {planilha_path}...")
    try:
        df = pd.read_excel(planilha_path, dtype=str)
    except Exception as e:
        print(f"Erro ao ler a planilha: {e}")
        return

    print("O robô vai começar em 5 segundos. TIRE A MÃO DO MOUSE E TECLADO!")
    time.sleep(5)

    sucessos = 0
    pulados = 0

    for index, row in df.iterrows():
        nome = str(row['Nome']).strip()
        telefone_bruto = row['Telefone']
        
        telefone = limpar_telefone(telefone_bruto)
        if not telefone:
            continue

        # Trava anti-duplicidade
        if ja_enviado(telefone):
            print(f"[{telefone}] PULADO: {nome} já recebeu a mensagem anteriormente.")
            pulados += 1
            continue

        # Injeta o nome do cliente no template hardcoded
        mensagem_personalizada = MENSAGEM_TEMPLATE.format(nome=nome)
        mensagem_codificada = urllib.parse.quote(mensagem_personalizada)

        link_whatsapp = f"whatsapp://send?phone={telefone}&text={mensagem_codificada}"
        webbrowser.open(link_whatsapp)

        # Espera o WhatsApp abrir e carregar o chat
        time.sleep(4)

        # Aperta Enter
        pyautogui.press('enter')
        
        # Salva no banco de dados
        registrar_envio(telefone)
        
        print(f"[{sucessos + 1}] SUCESSO: Mensagem enviada para {nome} ({telefone})")
        sucessos += 1

        # Pausa humana (Gotejamento)
        time.sleep(5)

    print("\n" + "="*30)
    print(f"DISPARO FINALIZADO!")
    print(f"Mensagens enviadas agora: {sucessos}")
    print(f"Mensagens puladas (já enviadas antes): {pulados}")
    print("="*30)

if __name__ == "__main__":
    disparar_campanha("lista.xlsx")