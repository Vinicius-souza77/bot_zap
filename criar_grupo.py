"""Seleciona as pessoas de uma planilha na tela "Novo grupo" do WhatsApp.

Como usar:
  1. No ABRIR ROBO.bat, escolha a opção 4 (ou rode: python criar_grupo.py)
  2. Digite o nome da planilha. Ela precisa da coluna Telefone.
  3. O robô procura cada número e seleciona a pessoa.
  4. Você confere no WhatsApp, dá o nome e cria o grupo.

Este robô NÃO cria o grupo: ele para na seleção e nunca clica em "Avançar".
Ele também não usa teclado nem mouse e não envia mensagens.
"""
import os
import re
import sys
import time

import pandas as pd
import uiautomation as uia
import win32con
import win32gui

from disparo_desktop import PASTA, limpar_telefone
from extrair_grupo import ESPERA_TELA, MARCAS_INVISIVEIS, TELEFONE_BR, TELEFONE_FORA, TENTATIVAS, clicar, papel

PASTAS_PLANILHAS = ("", "grupos", "envios")  # onde o robô procura a planilha
LIMITE_GRUPO = 1023     # o WhatsApp aceita 1024 pessoas por grupo, contando você
ESPERA_BUSCA = 25       # segundos, no máximo, para o WhatsApp achar um número
ESPERA_LEITURA = 1      # segundos entre uma olhada na tela e outra
MAX_DEMORAS = 3         # para depois de tantas buscas seguidas sem resposta

# Os ÚNICOS botões em que o robô clica, além da pessoa encontrada na busca.
BOTAO_NOVA_CONVERSA = r"Nova conversa"
BOTAO_NOVO_GRUPO = r"Novo grupo"

# Textos que o robô só lê, para saber onde está.
TITULO = "Adicionar membros ao grupo"
CAMPO_BUSCA = r"Pesquisar nome, número ou @.*"
LISTA_SELECIONADOS = "Contatos selecionados"
FIM_DA_LISTA = "Avançar"  # o robô nunca clica aqui

SEM_RESULTADO = "a busca não chegou a um resultado claro"


class ErroGrupo(Exception):
    pass


# ---------- Planilha ----------

def listar_planilhas():
    """Nomes como "lista" e "grupos/Nome do grupo", sem o .xlsx."""
    nomes = []
    for pasta in PASTAS_PLANILHAS:
        caminho = os.path.join(PASTA, pasta)
        if os.path.isdir(caminho):
            for arquivo in sorted(os.listdir(caminho)):
                if arquivo.lower().endswith(".xlsx") and not arquivo.startswith("~$"):
                    nomes.append((pasta + "/" if pasta else "") + arquivo[:-len(".xlsx")])
    return nomes


def achar_planilha(digitado, nomes):
    """Acha a planilha pelo nome, com ou sem a pasta e com ou sem o .xlsx."""
    procurado = digitado.strip().strip('"').strip().replace("\\", "/").lower()
    if procurado.endswith(".xlsx"):
        procurado = procurado[:-len(".xlsx")]
    achadas = [n for n in nomes if n.lower() == procurado]
    if not achadas:
        achadas = [n for n in nomes if n.split("/")[-1].lower() == procurado]
    if len(achadas) > 1:
        raise ErroGrupo(f"há mais de uma planilha com esse nome. Digite com a pasta: {' ou '.join(achadas)}")
    if not achadas:
        raise ErroGrupo(f"não achei a planilha '{digitado.strip()}'.")
    return achadas[0]


def ler_pessoas(planilha):
    """Devolve (pessoas, repetidos, inválidos). Cada pessoa é (nome, telefone)."""
    try:
        df = pd.read_excel(os.path.join(PASTA, planilha + ".xlsx"), dtype=str)
    except Exception as erro:
        raise ErroGrupo(f"não consegui ler a planilha '{planilha}': {erro}")
    colunas = {str(coluna).strip().lower(): coluna for coluna in df.columns}
    if "telefone" not in colunas:
        raise ErroGrupo(f"a planilha '{planilha}' precisa da coluna Telefone.")
    df = df.dropna(how="all").fillna("")

    pessoas, repetidos, invalidos = {}, 0, []
    nomes = df[colunas["nome"]] if "nome" in colunas else [""] * len(df)
    for nome, bruto in zip(nomes, df[colunas["telefone"]]):
        nome, telefone = nome.strip(), limpar_telefone(bruto)
        if not telefone:
            invalidos.append(f"{nome or 'sem nome'} ({bruto or 'sem telefone'})")
        elif telefone in pessoas:
            repetidos += 1
        else:
            pessoas[telefone] = nome
    return [(nome, telefone) for telefone, nome in pessoas.items()], repetidos, invalidos


# ---------- Tela "Adicionar membros ao grupo" ----------

class Tela:
    def __init__(self):
        self.campo = None         # campo de busca
        self.contatos = []        # (botão, texto) de cada pessoa listada na busca
        self.selecionados = 0     # quantos itens há em "Contatos selecionados"
        self.procurando = False   # o WhatsApp ainda está buscando
        self.ninguem = False      # "Nenhum contato encontrado"


def ler_tela_grupo(pagina):
    """Lê só o pedaço entre o título e o "Avançar". Devolve None se não achar os dois."""
    tela, no_grupo, nivel_lista, botao = Tela(), False, None, None
    try:
        for controle, nivel in uia.WalkControl(pagina):
            tipo = controle.ControlTypeName
            texto = MARCAS_INVISIVEIS.sub("", controle.Name or "").strip()

            if tipo == "EditControl" and re.fullmatch(CAMPO_BUSCA, texto):
                tela.campo = controle
            if not no_grupo:
                no_grupo = tipo == "TextControl" and texto == TITULO
                continue

            if nivel_lista is not None:
                if nivel > nivel_lista:
                    tela.selecionados += 1  # quem já foi selecionado não é resultado da busca
                    continue
                nivel_lista = None

            if tipo == "ListControl" and texto == LISTA_SELECIONADOS:
                nivel_lista = nivel
            elif tipo == "ButtonControl":
                if texto == FIM_DA_LISTA:
                    return tela if tela.campo else None
                botao = (controle, texto)
            elif tipo == "DataItemControl" and botao and texto and botao[1].startswith(texto):
                if papel(controle) == "gridcell":  # uma pessoa é um botão com o nome dentro
                    tela.contatos.append(botao)
                    botao = None
            elif texto.startswith("Procurando"):
                tela.procurando = True
            elif texto.startswith("Nenhum contato"):
                tela.ninguem = True
    except Exception:
        pass  # a tela mudou no meio da leitura
    return None


def ler_com_calma(pagina):
    """Igual a ler_tela_grupo, mas tenta de novo antes de concluir que a tela fechou."""
    for _ in range(TENTATIVAS):
        tela = ler_tela_grupo(pagina)
        if tela:
            return tela
        time.sleep(ESPERA_LEITURA)
    raise ErroGrupo("a tela 'Novo grupo' fechou ou mudou.")


def preencher_busca(pagina, texto):
    for _ in range(TENTATIVAS):
        tela = ler_com_calma(pagina)
        try:
            tela.campo.GetPattern(uia.PatternId.ValuePattern).SetValue(texto)
            return
        except Exception:
            time.sleep(ESPERA_LEITURA)  # o campo foi refeito bem nesta hora
    raise ErroGrupo("não consegui digitar na busca do WhatsApp.")


def limpar_busca(pagina):
    """Esvazia a busca e espera a lista de contatos voltar, para não clicar na pessoa errada.

    Com o WhatsApp lento, o resultado anterior pode demorar a sair (ou até a aparecer).
    """
    preencher_busca(pagina, "")
    limite = time.time() + ESPERA_BUSCA
    while time.time() < limite:
        time.sleep(ESPERA_LEITURA)
        tela = ler_com_calma(pagina)
        if len(tela.contatos) > 1 and not tela.procurando and not tela.ninguem:
            return
    raise ErroGrupo("a lista de contatos não voltou depois da busca.")


def esperar_resultado(pagina):
    """Espera a busca terminar. Só vale o resultado que aparece igual em duas leituras seguidas."""
    anterior = None
    limite = time.time() + ESPERA_BUSCA
    while time.time() < limite:
        time.sleep(ESPERA_LEITURA)
        tela = ler_com_calma(pagina)
        atual = [texto for _, texto in tela.contatos]
        terminou = not tela.procurando and (len(atual) == 1 or (not atual and tela.ninguem))
        if terminou and atual == anterior:
            return tela
        anterior = atual if terminou else None
    return None


def motivo_para_nao_clicar(texto, telefone):
    """Confere se o resultado é mesmo a pessoa procurada."""
    if re.search(r"convid", texto, re.IGNORECASE):
        return "o WhatsApp só ofereceu enviar convite"
    visivel = TELEFONE_BR.search(texto)
    if TELEFONE_FORA.search(texto) or (visivel and limpar_telefone(visivel.group()) != telefone):
        return "a busca mostrou outro número"
    return None


def selecionar(pagina, telefone):
    """Procura e seleciona uma pessoa. Devolve None se deu certo, ou o motivo se não deu."""
    limpar_busca(pagina)
    preencher_busca(pagina, telefone)
    tela = esperar_resultado(pagina)
    if not tela:
        return SEM_RESULTADO
    if not tela.contatos:
        return "não encontrado no WhatsApp"

    botao, texto = tela.contatos[0]
    motivo = motivo_para_nao_clicar(texto, telefone)
    if motivo:
        return motivo

    botao.GetPattern(uia.PatternId.InvokePattern).Invoke()
    for _ in range(TENTATIVAS):
        time.sleep(ESPERA_LEITURA)
        if ler_com_calma(pagina).selecionados > tela.selecionados:
            return None
    raise ErroGrupo(f"cliquei em {telefone}, mas não vi a pessoa entrar nos selecionados. Confira na tela.")


# ---------- Execução ----------

def abrir_tela_grupo():
    """Abre "Nova conversa" > "Novo grupo" e devolve a página do WhatsApp."""
    janela = uia.WindowControl(searchDepth=1, ClassName="WinUIDesktopWin32WindowClass", RegexName=".*WhatsApp.*")
    if not janela.Exists(3):
        raise ErroGrupo("o WhatsApp não está aberto.")
    if win32gui.IsIconic(janela.NativeWindowHandle):
        win32gui.ShowWindow(janela.NativeWindowHandle, win32con.SW_SHOWNOACTIVATE)  # mostra sem roubar o foco
        time.sleep(ESPERA_TELA)

    pagina = janela.DocumentControl(AutomationId="RootWebArea")
    if not pagina.Exists(5):
        raise ErroGrupo("não consegui ler a tela do WhatsApp.")
    if ler_tela_grupo(pagina):
        raise ErroGrupo("a tela 'Novo grupo' já está aberta. Clique em Voltar no WhatsApp e rode de novo.")
    if not clicar(pagina, BOTAO_NOVA_CONVERSA) or not clicar(pagina, BOTAO_NOVO_GRUPO):
        raise ErroGrupo("não achei o botão 'Novo grupo' no WhatsApp.")
    if ler_com_calma(pagina).selecionados:
        raise ErroGrupo("já havia pessoas selecionadas na tela 'Novo grupo'. Clique em Voltar e rode de novo.")
    return pagina


def selecionar_todos(pagina, pessoas):
    """Devolve (selecionados, não selecionados com o motivo, por que parou antes do fim)."""
    selecionados, recusados, demoras = [], [], 0
    parada = None
    try:
        for posicao, (nome, telefone) in enumerate(pessoas, 1):
            motivo = selecionar(pagina, telefone)
            rotulo = f"{nome} ({telefone})" if nome else telefone
            print(f"[{posicao}/{len(pessoas)}] {rotulo}: {motivo or 'selecionado'}")
            if motivo:
                recusados.append(f"{rotulo}: {motivo}")
            else:
                selecionados.append(telefone)
            demoras = demoras + 1 if motivo == SEM_RESULTADO else 0
            if demoras >= MAX_DEMORAS:
                raise ErroGrupo(f"{MAX_DEMORAS} buscas seguidas sem resultado claro. Veja se o WhatsApp está com internet.")
        limpar_busca(pagina)
    except ErroGrupo as erro:
        parada = str(erro)
    except KeyboardInterrupt:
        parada = "você interrompeu."
    except Exception as erro:
        parada = f"o WhatsApp parou de responder ({erro})."
    return selecionados, recusados, parada


def mostrar_resumo(planilha, pessoas, repetidos, invalidos):
    print("\n" + "=" * 50)
    print("CONFIRA ANTES DE COMEÇAR")
    print("=" * 50)
    print(f"Planilha:             {planilha}")
    print(f"Pessoas para o grupo: {len(pessoas)}")
    if repetidos:
        print(f"  Repetidos na planilha: {repetidos}")
    if invalidos:
        print(f"  Telefones inválidos: {len(invalidos)} -> {', '.join(invalidos[:5])}"
              + (" ..." if len(invalidos) > 5 else ""))
    print("\nO robô só vai SELECIONAR as pessoas. Quem cria o grupo é você, no final.")
    print("Coloque só quem aceitou participar: denúncias podem bloquear o seu número.")
    print("Não mexa no WhatsApp enquanto ele trabalha. Para parar: Ctrl+C nesta janela.")
    print("=" * 50)


def mostrar_final(pessoas, selecionados, recusados, parada):
    print("\n" + "=" * 50)
    if parada:
        print(f"PAROU ANTES DO FIM: {parada}")
    print(f"Selecionados: {len(selecionados)} de {len(pessoas)}")
    if recusados:
        print(f"NÃO selecionados: {len(recusados)}")
        for linha in recusados:
            print(f"   {linha}")
    print("\nO GRUPO AINDA NÃO FOI CRIADO. Agora é com você, no WhatsApp:")
    print("  Para criar: confira as pessoas, clique em Avançar, dê o nome e crie.")
    print("  Para desistir: clique em Voltar.")
    print("=" * 50)


def perguntar(texto):
    try:
        return input(texto).strip()
    except EOFError:
        return ""


def criar_grupo():
    nomes = listar_planilhas()
    if not nomes:
        raise ErroGrupo("nenhuma planilha encontrada na pasta do robô.")
    print("Planilhas encontradas:")
    for nome in nomes:
        print(f"   {nome}")
    digitado = perguntar("\nDigite o nome da planilha (ou só Enter para cancelar): ")
    if not digitado:
        print("Cancelado. Nada foi feito.")
        return

    planilha = achar_planilha(digitado, nomes)
    pessoas, repetidos, invalidos = ler_pessoas(planilha)
    if not pessoas:
        raise ErroGrupo(f"a planilha '{planilha}' não tem nenhum telefone válido.")
    if len(pessoas) > LIMITE_GRUPO:
        raise ErroGrupo(f"a planilha tem {len(pessoas)} pessoas, e o WhatsApp aceita até {LIMITE_GRUPO} por grupo.")

    mostrar_resumo(planilha, pessoas, repetidos, invalidos)
    if perguntar("Digite SELECIONAR e aperte Enter (ou só Enter para cancelar): ").upper() != "SELECIONAR":
        print("Cancelado. Nada foi feito.")
        return

    print("\nAbrindo a tela 'Novo grupo'...")
    pagina = abrir_tela_grupo()
    mostrar_final(pessoas, *selecionar_todos(pagina, pessoas))


if __name__ == "__main__":
    try:
        criar_grupo()
    except ErroGrupo as erro:
        sys.exit(f"ERRO: {erro}")
    except KeyboardInterrupt:
        sys.exit("\nInterrompido. Nenhum grupo foi criado.")
