"""Salva em uma planilha os números dos membros NÃO SALVOS de um grupo do WhatsApp.

Como usar:
  1. Abra o grupo no WhatsApp (a conversa dele precisa estar na tela).
  2. No ABRIR ROBO.bat, escolha a opção 1 (ou rode: python extrair_grupo.py)
  3. A planilha sai em grupos/<nome do grupo>.xlsx, com a coluna Telefone.
  4. Para disparar, coloque no .env: PLANILHA="grupos/<nome do grupo>.xlsx"

Este robô só LÊ a tela. Ele não usa teclado nem mouse e não envia mensagens.
"""
import os
import re
import sys
import time

import uiautomation as uia
import win32con
import win32gui
from openpyxl import Workbook

from disparo_desktop import PASTA, limpar_telefone, nome_arquivo

PASTA_GRUPOS = os.path.join(PASTA, "grupos")
ESPERA_TELA = 2.5   # segundos para o painel ou a lista abrir
ESPERA_ROLAGEM = 1  # segundos para a lista carregar depois de rolar
TENTATIVAS = 4      # releituras quando a tela muda no meio da leitura
MAX_FALHAS = 10     # quantas vezes retomar a lista se a rolagem falhar

# Os ÚNICOS botões em que o robô pode clicar. A tela de membros também tem botões
# como "Remover" e "Sair do grupo", então o texto precisa bater por inteiro.
BOTAO_DADOS = r"Dados do grupo .+"
BOTAO_VER_TODOS = r"(Ver|Visualizar|Mostrar|Gerenciar) tudo \(mais [\d.]+\)"
BOTAO_FECHAR = r"Fechar"

# Telefone brasileiro sozinho no texto: +55 41 99999-9999
TELEFONE_BR = re.compile(r"\+55\s?\(?\d{2}\)?\s?\d{4,5}[-\s\u2010-\u2015]?\d{4}")
TELEFONE_FORA = re.compile(r"\+(?!55)\d[\d\s()\-\u2010-\u2015]{6,}\d")
MARCAS_INVISIVEIS = re.compile("[\u200e\u200f\u202a-\u202e\u2066-\u2069]")


class ErroExtracao(Exception):
    pass


# ---------- Leitura da tela ----------

def ler_tela(raiz):
    """Lista (controle, tipo, texto) do que está em um pedaço da tela e diz se leu tudo."""
    nos, leu_tudo = [], True
    try:
        for controle, _prof in uia.WalkControl(raiz):
            try:
                texto = MARCAS_INVISIVEIS.sub("", controle.Name or "").strip()
                nos.append((controle, controle.ControlTypeName, texto))
            except Exception:
                leu_tudo = False  # este item mudou durante a leitura
    except Exception:
        leu_tudo = False  # a tela mudou no meio da leitura
    return nos, leu_tudo


def ler_nos(raiz):
    """Igual a ler_tela, mas tenta de novo se a tela mudou no meio."""
    melhor = []
    for _ in range(TENTATIVAS):
        nos, leu_tudo = ler_tela(raiz)
        if len(nos) > len(melhor):
            melhor = nos
        if leu_tudo:
            break
        time.sleep(0.3)
    return melhor


def clicar(raiz, botao):
    """Aciona o primeiro botão cujo texto bate por inteiro. Devolve False se não achar."""
    for controle, tipo, texto in ler_nos(raiz):
        if tipo == "ButtonControl" and re.fullmatch(botao, texto):
            controle.GetPattern(uia.PatternId.InvokePattern).Invoke()
            time.sleep(ESPERA_TELA)
            return True
    return False


def achar(raiz, tipo_procurado, padrao):
    for controle, tipo, texto in ler_nos(raiz):
        if tipo == tipo_procurado and re.fullmatch(padrao, texto, re.IGNORECASE):
            return controle
    return None


def achar_painel(pagina):
    return achar(pagina, "GroupControl", r"Dados do grupo")


def achar_janela_membros(pagina):
    return achar(pagina, "WindowControl", r".*membros.*")


def achar_rolagem(raiz):
    """Devolve a área que rola na vertical (a mais interna), ou None se nada rola."""
    for _ in range(TENTATIVAS):
        rolagem, leu_tudo = None, True
        for controle, _tipo, _texto in ler_nos(raiz):
            try:
                padrao = controle.GetPattern(uia.PatternId.ScrollPattern)
                if padrao and padrao.VerticallyScrollable:
                    rolagem = padrao
            except Exception:
                leu_tudo = False  # este item sumiu da tela
        if rolagem or leu_tudo:
            return rolagem
        time.sleep(0.3)
    return None


def total_de_membros(painel):
    """Total que o próprio WhatsApp informa no painel ("432 membros")."""
    botao = achar(painel, "ButtonControl", r"[\d.]+ membros")
    return int(re.sub(r"\D", "", botao.Name)) if botao else 0


def papel(controle):
    try:
        return controle.AriaRole
    except Exception:
        return ""  # este item sumiu da tela


# ---------- Coleta ----------

class Coleta:
    def __init__(self):
        self.telefones = {}         # dict em vez de set para manter a ordem da lista
        self.linhas = set()
        self.estrangeiros = set()
        self.ocultos = set()        # não salvos ("~ Nome") sem número visível
        self.leituras_com_falha = 0

    def ler(self, raiz):
        """Soma o que encontrar a cada tentativa, até conseguir uma leitura sem falhas."""
        for _ in range(TENTATIVAS):
            nos, leu_tudo = ler_tela(raiz)
            self.somar(nos)
            if leu_tudo:
                return
            time.sleep(0.3)
        self.leituras_com_falha += 1

    def somar(self, nos):
        botao = ""
        for controle, tipo, texto in nos:
            if tipo == "ButtonControl":
                botao = texto
            if TELEFONE_BR.fullmatch(texto):
                telefone = limpar_telefone(texto)
                if telefone:
                    self.telefones[telefone] = True
            elif TELEFONE_FORA.fullmatch(texto):
                self.estrangeiros.add(texto)

            # Um membro é uma linha de tabela (grupo em que você é admin) ou um botão
            # com o nome dentro (demais grupos). O texto da linha junta nome e número.
            linha = ""
            if texto and tipo in ("DataItemControl", "ListItemControl"):
                funcao = papel(controle)
                if funcao in ("row", "listitem"):
                    linha = texto
                elif funcao == "gridcell" and botao.startswith(texto):
                    linha = botao
            if linha:
                self.linhas.add(linha)
                if linha.startswith("~") and "+" not in linha:
                    self.ocultos.add(linha)


def coletar_membros(pagina, painel):
    """Lê a lista de membros inteira, rolando até o fim. Diz também se chegou ao fim."""
    coleta = Coleta()
    tem_janela = clicar(painel, BOTAO_VER_TODOS)

    def achar_area():
        # Grupo pequeno não tem janela: todos os membros já aparecem no próprio painel.
        return achar_janela_membros(pagina) if tem_janela else achar_painel(pagina)

    def ler():
        lista = area if tem_janela else achar(area, "GroupControl", r"Lista de membros.*")
        if lista:
            coleta.ler(lista)

    area = achar_area()
    if not area:
        raise ErroExtracao("a lista completa de membros não abriu.")
    rolagem = achar_rolagem(area)
    ler()
    if not rolagem:
        return coleta, True

    posicao, paradas, falhas = 0, 0, 0
    while posicao < 99.9 and paradas < 3:
        try:
            # Rola menos que uma tela por vez, para nenhuma linha ficar sem ser lida.
            passo = max(rolagem.VerticalViewSize * 0.7, 0.2)
            rolagem.SetScrollPercent(-1, min(100, posicao + passo))
            time.sleep(ESPERA_ROLAGEM)
            ler()
            nova = rolagem.VerticalScrollPercent
        except Exception:
            # O WhatsApp às vezes refaz a lista no meio: acha de novo e continua de onde parou.
            # Se ela sumiu de vez, fica com o que já foi lido em vez de perder tudo.
            falhas += 1
            time.sleep(ESPERA_TELA)
            area = achar_area()
            rolagem = achar_rolagem(area) if area else None
            if not rolagem or falhas > MAX_FALHAS:
                print("\nA lista de membros fechou ou parou de responder.")
                return coleta, False
            continue
        paradas = paradas + 1 if nova <= posicao else 0
        posicao = max(posicao, nova)
        print(f"\rLendo membros... {posicao:3.0f}% | números encontrados: {len(coleta.telefones)}", end="")
    print()
    return coleta, posicao >= 99.9


# ---------- Planilha ----------

def verificar_arquivo_livre(caminho):
    """Falha antes da leitura, e não depois, se a planilha estiver aberta no Excel."""
    if os.path.exists(caminho):
        try:
            with open(caminho, "r+b"):
                pass
        except PermissionError:
            raise ErroExtracao(f"feche a planilha '{os.path.basename(caminho)}' no Excel e rode de novo.")


def salvar_planilha(caminho, telefones):
    wb = Workbook()
    ws = wb.active
    ws.append(["Telefone"])
    for telefone in telefones:
        ws.append([telefone])
        ws.cell(ws.max_row, 1).number_format = "@"  # texto, para o Excel não arredondar
    ws.column_dimensions["A"].width = 20
    wb.save(caminho)


def mostrar_amostra(coleta):
    """Mostra o formato das linhas sem revelar dados: letras viram x e números viram 9."""
    print("Formato das linhas lidas (nomes e números mascarados):")
    for linha in sorted(coleta.linhas, key=lambda t: not t.startswith("~"))[:5]:
        print("   ", re.sub(r"[^\W\d_]", "x", re.sub(r"\d", "9", linha))[:100])


# ---------- Execução ----------

def extrair():
    janela = uia.WindowControl(searchDepth=1, ClassName="WinUIDesktopWin32WindowClass", RegexName=".*WhatsApp.*")
    if not janela.Exists(3):
        raise ErroExtracao("o WhatsApp não está aberto.")

    identificador = janela.NativeWindowHandle
    minimizada = win32gui.IsIconic(identificador)
    if minimizada:
        win32gui.ShowWindow(identificador, win32con.SW_SHOWNOACTIVATE)  # mostra sem roubar o foco
        time.sleep(ESPERA_TELA)

    pagina = None
    try:
        pagina = janela.DocumentControl(AutomationId="RootWebArea")
        if not pagina.Exists(5):
            raise ErroExtracao("não consegui ler a tela do WhatsApp.")

        botao = achar(pagina, "ButtonControl", BOTAO_DADOS)
        if not botao:
            raise ErroExtracao("nenhum grupo aberto. Abra a conversa do grupo no WhatsApp e rode de novo.")
        grupo = MARCAS_INVISIVEIS.sub("", botao.Name).strip()[len("Dados do grupo "):].strip()

        os.makedirs(PASTA_GRUPOS, exist_ok=True)
        caminho = os.path.join(PASTA_GRUPOS, nome_arquivo(grupo))
        verificar_arquivo_livre(caminho)

        print(f"Grupo: {grupo}")
        painel = achar_painel(pagina)
        if not painel:
            clicar(pagina, BOTAO_DADOS)
            painel = achar_painel(pagina)
        if not painel:
            raise ErroExtracao("o painel 'Dados do grupo' não abriu.")

        total = total_de_membros(painel)
        coleta, completa = coletar_membros(pagina, painel)
    finally:
        if pagina:
            for aberto in (achar_janela_membros(pagina), achar_painel(pagina)):
                if aberto:
                    clicar(aberto, BOTAO_FECHAR)
        if minimizada:
            win32gui.ShowWindow(identificador, win32con.SW_SHOWMINNOACTIVE)

    print("\n" + "=" * 30)
    print(f"Linhas de membros lidas: {len(coleta.linhas)} de {total or '?'}")
    print(f"Não salvos com número: {len(coleta.telefones)}")
    if coleta.ocultos:
        print(f"Não salvos SEM número visível: {len(coleta.ocultos)}")
    if coleta.estrangeiros:
        print(f"Números de outros países (ignorados): {len(coleta.estrangeiros)}")
    if not completa or len(coleta.linhas) < total * 0.95:
        print("ATENÇÃO: a lista não foi lida até o fim. Pode faltar gente na planilha.")

    if coleta.leituras_com_falha:
        print(f"ATENÇÃO: {coleta.leituras_com_falha} trecho(s) da lista falharam na leitura. "
              "Rode de novo se faltar gente.")

    if coleta.telefones:
        salvar_planilha(caminho, coleta.telefones)
        print(f"Planilha salva: {caminho}")
        print(f'Para enviar a este grupo, coloque na configuração: PLANILHA="grupos/{os.path.basename(caminho)}"')
    else:
        print("Nenhum número encontrado. A planilha não foi criada.")
        mostrar_amostra(coleta)
    print("=" * 30)


if __name__ == "__main__":
    try:
        extrair()
    except ErroExtracao as erro:
        sys.exit(f"ERRO: {erro}")
