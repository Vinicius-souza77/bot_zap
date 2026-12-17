import os
import re
import sqlite3
import time
import urllib.parse
import webbrowser
from io import BytesIO

import pandas as pd
import pyautogui
import uiautomation as uia
import win32clipboard
import win32gui
from dotenv import dotenv_values
from openpyxl import Workbook
from PIL import Image, ImageOps

# Tudo é lido da pasta onde este arquivo está, não da pasta onde o comando foi digitado.
PASTA = os.path.dirname(os.path.abspath(__file__))
CAMINHO_ENV = os.path.join(PASTA, ".env")
CAMINHO_BANCO = os.path.join(PASTA, "controle_disparos.db")
PASTA_IMAGENS = os.path.join(PASTA, "imagens")
PASTA_ENVIOS = os.path.join(PASTA, "envios")
EXTENSOES_IMAGEM = (".png", ".jpg", ".jpeg", ".bmp", ".webp")


# ---------- Configuração (arquivo .env) ----------

_env = dotenv_values(CAMINHO_ENV, interpolate=False, encoding="utf-8-sig")
ERROS_CONFIG = []  # conferidos no início do disparo, antes de qualquer envio


def _texto(chave, obrigatorio=False):
    valor = (_env.get(chave) or "").strip()
    if obrigatorio and not valor:
        ERROS_CONFIG.append(f"{chave} está vazio ou faltando.")
    return valor


def _sim_ou_nao(chave):
    valor = _texto(chave).lower()
    if valor in ("sim", "s", "true", "1"):
        return True
    if valor in ("não", "nao", "n", "false", "0"):
        return False
    ERROS_CONFIG.append(f"{chave} precisa ser sim ou não.")
    return False


def _segundos(chave, padrao):
    valor = _texto(chave)
    if not valor:
        return padrao
    if re.fullmatch(r"\d+([.,]\d+)?", valor):
        return float(valor.replace(",", "."))
    ERROS_CONFIG.append(f"{chave} precisa ser um número de segundos.")
    return padrao


MENSAGEM_TEMPLATE = _texto("MENSAGEM", obrigatorio=True)
IMAGEM = _texto("IMAGEM")
PLANILHA = _texto("PLANILHA", obrigatorio=True)
CAMPANHA = _texto("CAMPANHA", obrigatorio=True).lower()  # "Promo" e "promo" são a mesma campanha
NUMERO = " ".join(_texto("NUMERO", obrigatorio=True).lower().split())
REENVIAR_POR_OUTRO_NUMERO = _sim_ou_nao("REENVIAR_POR_OUTRO_NUMERO")
ESPERA_ABRIR_CHAT = _segundos("ESPERA_ABRIR_CHAT", 4)
ESPERA_IMAGEM = _segundos("ESPERA_IMAGEM", 3)
PAUSA_ENTRE_ENVIOS = _segundos("PAUSA_ENTRE_ENVIOS", 5)

# Nome dado aos envios feitos antes do controle por campanha (19 a 21/05/2026).
CAMPANHA_LEGADO = "campanha_maio_2026"
NUMERO_LEGADO = "numero nao informado"

# Trava: o robô só aperta Enter depois de ver a mensagem no campo da conversa certa.
CAMPO_MENSAGEM = "Digite uma mensagem"  # o WhatsApp completa com "para Fulano"
LIMITE_CONVERSA = 20    # segundos a mais, no máximo, para a conversa abrir
LIMITE_CONFERENCIA = 8  # segundos, no máximo, para as outras conferências
MARCAS_INVISIVEIS = re.compile("[\u200e\u200f\u202a-\u202e\u2066-\u2069]")

pyautogui.FAILSAFE = True  # jogar o mouse num canto da tela interrompe o robô


# ---------- Banco de dados ----------

def init_db():
    """Cria a tabela de envios e migra o banco antigo (que só tinha o telefone)."""
    conn = sqlite3.connect(CAMINHO_BANCO)
    cur = conn.cursor()
    cur.execute('''
        CREATE TABLE IF NOT EXISTS envios (
            campanha   TEXT NOT NULL,
            numero     TEXT NOT NULL,  -- qual dos seus números enviou
            telefone   TEXT NOT NULL,
            nome       TEXT,
            data_envio TEXT NOT NULL,
            PRIMARY KEY (campanha, numero, telefone)
        )
    ''')

    tabela_antiga = cur.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'envios_log'"
    ).fetchone()
    if tabela_antiga:
        antigos = cur.execute("SELECT telefone, data_envio FROM envios_log").fetchall()
        for telefone, data_envio in antigos:
            telefone = limpar_telefone(telefone) or telefone
            cur.execute(
                "INSERT OR IGNORE INTO envios (campanha, numero, telefone, nome, data_envio) "
                "VALUES (?, ?, ?, NULL, ?)",
                (CAMPANHA_LEGADO, NUMERO_LEGADO, telefone, data_envio),
            )
        cur.execute("ALTER TABLE envios_log RENAME TO envios_log_antigo")
        print(f"Banco migrado: {len(antigos)} envios antigos passaram para a campanha '{CAMPANHA_LEGADO}'.")

    conn.commit()
    conn.close()


def numeros_que_enviaram(telefone):
    """Diz quais dos seus números já mandaram esta campanha para o telefone."""
    conn = sqlite3.connect(CAMINHO_BANCO)
    linhas = conn.execute(
        "SELECT numero FROM envios WHERE campanha = ? AND telefone = ? ORDER BY data_envio",
        (CAMPANHA, telefone),
    ).fetchall()
    conn.close()
    return [numero for (numero,) in linhas]


def registrar_envio(telefone, nome):
    """Grava o envio no banco, com o número que enviou."""
    conn = sqlite3.connect(CAMINHO_BANCO)
    conn.execute(
        "INSERT OR IGNORE INTO envios (campanha, numero, telefone, nome, data_envio) "
        "VALUES (?, ?, ?, ?, datetime('now', 'localtime'))",
        (CAMPANHA, NUMERO, telefone, nome),
    )
    conn.commit()
    conn.close()


def completar_nome(telefone, nome):
    """Preenche o nome nos envios antigos, que só guardavam o telefone."""
    conn = sqlite3.connect(CAMINHO_BANCO)
    conn.execute("UPDATE envios SET nome = ? WHERE telefone = ? AND coalesce(nome, '') = ''", (nome, telefone))
    conn.commit()
    conn.close()


def nome_arquivo(nome):
    """Troca os caracteres que o Windows não aceita em nomes de arquivo."""
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", nome)
    nome = re.sub(r"\s+", " ", nome).strip(" .")[:120].strip(" .")
    return (nome or "sem nome") + ".xlsx"


def exportar_envios():
    """Gera uma planilha por número, em "envios", com quem recebeu mensagem dele."""
    conn = sqlite3.connect(CAMINHO_BANCO)
    linhas = conn.execute(
        "SELECT numero, nome, telefone, campanha, data_envio FROM envios ORDER BY numero, data_envio"
    ).fetchall()
    conn.close()

    por_numero = {}
    for numero, *dados in linhas:
        por_numero.setdefault(numero, []).append(dados)

    os.makedirs(PASTA_ENVIOS, exist_ok=True)
    print("\nHistórico por número (pasta envios):")
    for numero, envios in por_numero.items():
        wb = Workbook()
        ws = wb.active
        ws.append(["Nome", "Telefone", "Campanha", "Data"])
        for dados in envios:
            ws.append(dados)
        for coluna, largura in (("A", 35), ("B", 18), ("C", 25), ("D", 20)):
            ws.column_dimensions[coluna].width = largura
        arquivo = nome_arquivo(numero)
        try:
            wb.save(os.path.join(PASTA_ENVIOS, arquivo))
            print(f"  {arquivo}: {len(envios)} envios")
        except PermissionError:
            print(f"  {arquivo}: NÃO atualizada, está aberta no Excel. Feche e rode de novo.")


# ---------- Telefone e mensagem ----------

def limpar_telefone(telefone):
    """Converte o telefone para o formato do WhatsApp: 55 + DDD + número.

    Aceita (41) 99999-9999, 41 9 9999 9999, +55 41 99999-9999, 041999999999 etc.
    Celular sem o nono dígito ganha o 9. Devolve None se não parecer um número brasileiro.
    """
    texto = str(telefone).strip()
    if texto.lower() in ("", "nan", "none"):
        return None

    if re.fullmatch(r"[\d.,]+e\+?\d+", texto, re.IGNORECASE):
        return None  # 5,54E+12: o Excel já perdeu dígitos, poderia virar o número de outra pessoa
    texto = re.sub(r"\.0$", "", texto)  # número que o Excel guardou como decimal

    if re.match(r"\+(?!\s*55)", texto):
        return None  # outro país: sem isso, +47 9xxx xxxx viraria um celular do DDD 47

    num = re.sub(r"\D", "", texto).lstrip("0")

    if len(num) in (12, 13) and num.startswith("55"):
        num = num[2:]  # tira o DDI para analisar DDD + número
    if len(num) not in (10, 11):
        return None

    ddd, local = num[:2], num[2:]
    if not re.fullmatch(r"[1-9][1-9]", ddd):
        return None
    if len(local) == 8 and local[0] in "6789":
        local = "9" + local  # celular antigo, sem o nono dígito
    if len(local) == 9 and local[0] != "9":
        return None  # 9 dígitos só existem em celular, que começa com 9

    return f"55{ddd}{local}"


def montar_mensagem(nome):
    primeiro_nome = nome.split()[0] if nome else ""
    return MENSAGEM_TEMPLATE.replace("{nome}", nome).replace("{primeiro_nome}", primeiro_nome)


# ---------- Imagem, área de transferência e janela ----------

def localizar_imagem(nome):
    """Acha a foto na pasta "imagens" pelo nome, com ou sem a extensão."""
    procurado = nome.strip().lower()
    fotos = sorted(f for f in os.listdir(PASTA_IMAGENS) if f.lower().endswith(EXTENSOES_IMAGEM))
    achadas = [f for f in fotos if f.lower() == procurado]
    if not achadas:
        achadas = [f for f in fotos if os.path.splitext(f)[0].lower() == procurado]

    if len(achadas) > 1:
        raise ValueError(f"há mais de uma foto '{nome}' ({', '.join(achadas)}). Escreva também a extensão.")
    if not achadas:
        raise ValueError(f"a foto '{nome}' não está em {PASTA_IMAGENS}. "
                         f"Fotos encontradas: {', '.join(fotos) or 'nenhuma'}")
    return os.path.join(PASTA_IMAGENS, achadas[0])


def _colocar_no_clipboard(formato, dados):
    for tentativa in range(5):
        try:
            win32clipboard.OpenClipboard()
            break
        except Exception:
            time.sleep(0.2)  # outro programa estava usando a área de transferência
    else:
        win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(formato, dados)
    finally:
        win32clipboard.CloseClipboard()


def copiar_texto(texto):
    _colocar_no_clipboard(win32clipboard.CF_UNICODETEXT, texto)


def copiar_imagem(caminho):
    """Deixa a imagem na área de transferência, como se tivesse sido copiada com Ctrl+C."""
    with Image.open(caminho) as arquivo:
        origem = ImageOps.exif_transpose(arquivo)  # foto de celular: aplica a rotação correta
        if origem.mode == "RGB":
            imagem = origem.copy()
        else:
            rgba = origem.convert("RGBA")
            imagem = Image.new("RGB", rgba.size, (255, 255, 255))
            imagem.paste(rgba, mask=rgba.split()[3])  # transparência vira fundo branco
    buffer = BytesIO()
    imagem.save(buffer, "BMP")
    dados = buffer.getvalue()[14:]  # BMP sem o cabeçalho de arquivo = formato DIB do Windows
    _colocar_no_clipboard(win32clipboard.CF_DIB, dados)


def titulo_janela_ativa():
    return win32gui.GetWindowText(win32gui.GetForegroundWindow())


# ---------- Trava: conferir a tela antes do Enter ----------

class ParadaSegura(Exception):
    """Algo saiu do esperado e continuar poderia mandar a mensagem errada."""


def ler_campos():
    """Lista (nome, conteúdo) dos campos de texto do WhatsApp. Só lê. None se não conseguir."""
    for _ in range(3):
        try:
            janela = uia.WindowControl(searchDepth=1, ClassName="WinUIDesktopWin32WindowClass",
                                       RegexName=".*WhatsApp.*")
            pagina = janela.DocumentControl(AutomationId="RootWebArea")
            if not janela.Exists(1) or not pagina.Exists(2):
                return None
            campos = []
            for controle, _nivel in uia.WalkControl(pagina):
                if controle.ControlTypeName == "EditControl":
                    padrao = controle.GetPattern(uia.PatternId.ValuePattern)
                    nome = MARCAS_INVISIVEIS.sub("", controle.Name or "").strip()
                    campos.append((nome, (padrao.Value or "") if padrao else ""))
            return campos
        except Exception:
            time.sleep(0.3)  # a tela mudou no meio da leitura
    return None


def mesmo_texto(a, b):
    """Compara só letras e números: o WhatsApp muda espaços, quebras de linha e emojis."""
    def limpar(texto):
        return re.sub(r"[\W_]+", "", texto) or texto.strip()
    return limpar(a) == limpar(b)


def conversa_com_texto(mensagem):
    """O campo da conversa aberta, se a mensagem estiver escrita nele. Senão, None."""
    for nome, conteudo in ler_campos() or []:
        if nome.startswith(CAMPO_MENSAGEM) and mesmo_texto(conteudo, mensagem):
            return nome, conteudo
    return None


def esperar(condicao, segundos):
    """Repete a conferência até dar certo ou o tempo acabar."""
    limite = time.time() + segundos
    while True:
        resultado = condicao()
        if resultado or time.time() >= limite:
            return resultado
        time.sleep(0.5)


def whatsapp_na_frente():
    return "whatsapp" in titulo_janela_ativa().lower()


# ---------- Envio ----------

def colocar_foto(campo, mensagem, caminho_imagem):
    """Troca o texto da conversa, já conferida, pela foto com o texto na legenda."""
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("delete")
    if not esperar(lambda: (campo, "") in [(n, c.strip()) for n, c in ler_campos() or []], LIMITE_CONFERENCIA):
        raise ParadaSegura("o texto não saiu do campo para dar lugar à foto.")

    copiar_imagem(caminho_imagem)
    if not whatsapp_na_frente():
        raise ParadaSegura("outra janela entrou na frente do WhatsApp.")
    pyautogui.hotkey("ctrl", "v")  # cola a foto: abre a prévia com o campo de legenda
    time.sleep(ESPERA_IMAGEM)

    copiar_texto(mensagem)
    if not whatsapp_na_frente():
        raise ParadaSegura("outra janela entrou na frente do WhatsApp.")
    pyautogui.hotkey("ctrl", "v")  # cola o texto na legenda

    def texto_na_legenda():
        # Se o texto caiu no campo da conversa, e não na legenda, a foto não abriu.
        return any(nome != campo and mesmo_texto(conteudo, mensagem) for nome, conteudo in ler_campos() or [])
    if not esperar(texto_na_legenda, LIMITE_CONFERENCIA):
        raise ParadaSegura("não vi a foto aberta com o texto na legenda.")


def enviar(telefone, mensagem, caminho_imagem):
    """Envia para uma pessoa. Devolve None se a mensagem saiu, ou o motivo se não saiu.

    O link já abre a conversa com a mensagem escrita. Ver esse texto no campo é a prova
    de que a conversa certa abriu, por isso ele é usado também quando há foto.
    """
    antes = conversa_com_texto(mensagem)  # sobra de uma conversa anterior não vale como prova
    webbrowser.open(f"whatsapp://send?phone={telefone}&text={urllib.parse.quote(mensagem)}")
    time.sleep(ESPERA_ABRIR_CHAT)

    def conversa_certa():
        conversa = conversa_com_texto(mensagem)
        return conversa if conversa != antes else None
    conversa = esperar(conversa_certa, LIMITE_CONVERSA)
    if not conversa:
        return "a conversa não abriu com a mensagem (número sem WhatsApp, rascunho antigo ou WhatsApp lento)"
    if caminho_imagem:
        if not whatsapp_na_frente():
            return "a janela na frente não era o WhatsApp"
        colocar_foto(conversa[0], mensagem, caminho_imagem)
    if not whatsapp_na_frente():
        if caminho_imagem:
            raise ParadaSegura("outra janela entrou na frente do WhatsApp.")
        return "a janela na frente não era o WhatsApp"

    pyautogui.press("enter")

    def saiu():
        campos = ler_campos()
        return campos is not None and not any(mesmo_texto(conteudo, mensagem) for _, conteudo in campos)
    if not esperar(saiu, LIMITE_CONFERENCIA):
        raise ParadaSegura("apertei Enter, mas não vi a mensagem sair do campo. "
                           "Veja no WhatsApp se esta pessoa recebeu.")
    return None


def carregar_imagem():
    """Acha e testa a foto do .env antes de qualquer envio. Devolve None se não houver foto."""
    os.makedirs(PASTA_IMAGENS, exist_ok=True)
    if not IMAGEM:
        return None
    caminho = localizar_imagem(IMAGEM)
    with Image.open(caminho) as im:
        im.load()  # foto corrompida falha aqui
    return caminho


def ler_planilha():
    """Devolve a lista de (nome, telefone como está na planilha)."""
    try:
        df = pd.read_excel(os.path.join(PASTA, PLANILHA), dtype=str)
    except Exception as e:
        raise ValueError(f"não consegui ler a planilha '{PLANILHA}': {e}")
    if "Telefone" not in df.columns:
        raise ValueError(f"a planilha '{PLANILHA}' precisa da coluna Telefone.")
    if "Nome" not in df.columns:
        df["Nome"] = ""
    df["Nome"] = df["Nome"].fillna("").astype(str).str.strip()

    sem_nome = int((df["Nome"] == "").sum())
    if sem_nome and ("{nome}" in MENSAGEM_TEMPLATE or "{primeiro_nome}" in MENSAGEM_TEMPLATE):
        raise ValueError(f"a mensagem usa o nome, mas {sem_nome} contato(s) da planilha estão sem nome. "
                         "Preencha a coluna Nome ou tire {nome} e {primeiro_nome} da mensagem.")
    return list(zip(df["Nome"], df["Telefone"]))


def montar_fila(contatos):
    """Separa quem vai receber de quem deve ser pulado."""
    fila, ja_na_fila, invalidos = [], set(), []
    pulados = {"mesmo_numero": 0, "outro_numero": 0, "repetidos": 0}
    for nome, telefone_bruto in contatos:
        telefone = limpar_telefone(telefone_bruto)
        if not telefone:
            invalidos.append(f"{nome or 'sem nome'} ({telefone_bruto})")
            continue
        if telefone in ja_na_fila:
            pulados["repetidos"] += 1
            continue

        anteriores = numeros_que_enviaram(telefone)
        if anteriores and nome:
            completar_nome(telefone, nome)
        if NUMERO in anteriores:
            pulados["mesmo_numero"] += 1
        elif anteriores and not REENVIAR_POR_OUTRO_NUMERO:
            pulados["outro_numero"] += 1
        else:
            ja_na_fila.add(telefone)
            fila.append((nome, telefone))
    return fila, pulados, invalidos


def mostrar_resumo(fila, pulados, invalidos, caminho_imagem):
    print("\n" + "=" * 50)
    print("CONFIRA ANTES DE ENVIAR")
    print("=" * 50)
    print(f"Enviando pelo:  {NUMERO}  <- é esta a conta aberta no WhatsApp?")
    print(f"Campanha:       {CAMPANHA}")
    print(f"Planilha:       {PLANILHA}")
    print(f"Foto:           {os.path.basename(caminho_imagem) if caminho_imagem else 'nenhuma'}")
    print("Mensagem:")
    for linha in montar_mensagem(fila[0][0] if fila else "").splitlines():
        print(f"    {linha}")

    print(f"\nVÃO RECEBER AGORA: {len(fila)}")
    if pulados["mesmo_numero"]:
        print(f"  Pulados, já receberam pelo {NUMERO}: {pulados['mesmo_numero']}")
    if pulados["outro_numero"]:
        print(f"  Pulados, já receberam por outro número: {pulados['outro_numero']}")
    if pulados["repetidos"]:
        print(f"  Repetidos na planilha: {pulados['repetidos']}")
    if invalidos:
        print(f"  Telefones inválidos: {len(invalidos)} -> {', '.join(invalidos[:5])}"
              + (" ..." if len(invalidos) > 5 else ""))
    print(f"\nReenviar para quem já recebeu por outro número: "
          f"{'LIGADO' if REENVIAR_POR_OUTRO_NUMERO else 'DESLIGADO'}")
    print("=" * 50)


def confirmar():
    try:
        resposta = input("Digite ENVIAR e aperte Enter (ou só Enter para cancelar): ")
    except EOFError:
        return False
    return resposta.strip().upper() == "ENVIAR"


def enviar_fila(fila, caminho_imagem):
    webbrowser.open("whatsapp://")  # garante que o WhatsApp esteja aberto
    print("\nO robô vai começar em 8 segundos. TIRE A MÃO DO MOUSE E TECLADO!")
    print("Para parar no meio: jogue o mouse no canto da tela.\n")
    time.sleep(8)

    enviados = falhas_seguidas = 0
    for nome, telefone in fila:
        contato = nome or "contato sem nome"
        try:
            motivo = enviar(telefone, montar_mensagem(nome), caminho_imagem)
        except ParadaSegura as parada:
            print(f"PAREI em {contato} ({telefone}): {parada}")
            print("Esta pessoa NÃO foi marcada como enviada. Confira a conversa no WhatsApp antes de continuar.")
            break
        if not motivo:
            registrar_envio(telefone, nome)
            enviados += 1
            falhas_seguidas = 0
            print(f"[{enviados}/{len(fila)}] Enviado para {contato} ({telefone})")
        else:
            falhas_seguidas += 1
            print(f"NÃO enviado para {contato} ({telefone}): {motivo}.")
            if falhas_seguidas >= 3:
                print("Três falhas seguidas. Parei por segurança. Veja se o WhatsApp está normal.")
                break
        time.sleep(PAUSA_ENTRE_ENVIOS)  # pausa humana (gotejamento)

    print(f"\nFIM. Enviados: {enviados} | Faltaram: {len(fila) - enviados}")
    if enviados < len(fila):
        print("Para continuar de onde parou, rode de novo com a mesma campanha.")


def disparar_campanha():
    if not os.path.isfile(CAMINHO_ENV):
        print("ERRO: falta o arquivo .env. Copie o .env.example com o nome .env e preencha.")
        return
    if ERROS_CONFIG:
        print("ERRO na configuração (arquivo .env):")
        for erro in ERROS_CONFIG:
            print(f"  - {erro}")
        return
    try:
        caminho_imagem = carregar_imagem()
        contatos = ler_planilha()
    except (ValueError, OSError) as e:
        print(f"ERRO: {e}")
        return

    init_db()
    fila, pulados, invalidos = montar_fila(contatos)
    mostrar_resumo(fila, pulados, invalidos, caminho_imagem)

    if not fila:
        print("Ninguém para enviar. Se a mensagem é nova, troque o nome em CAMPANHA na configuração.")
    elif confirmar():
        enviar_fila(fila, caminho_imagem)
    else:
        print("Cancelado. Nada foi enviado.")
    exportar_envios()


if __name__ == "__main__":
    try:
        disparar_campanha()
    except (pyautogui.FailSafeException, KeyboardInterrupt):
        print("\nINTERROMPIDO. O que já foi enviado está registrado.")
        init_db()
        exportar_envios()
