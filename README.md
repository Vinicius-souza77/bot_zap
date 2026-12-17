# Robô do WhatsApp

Abra com dois cliques: **ABRIR ROBO.bat**

## Para enviar mensagens

1. No menu, escolha **2 - Configurar o envio**, preencha, salve e feche.
2. Escolha **3 - Enviar mensagens**.
3. Confira o resumo. Se estiver certo, digite `ENVIAR`. Se não, aperte só Enter: nada é enviado.

Não use o computador durante o envio. Para parar no meio, jogue o mouse no canto da tela.

Antes de cada envio, o robô confere se a conversa certa abriu. Se não abriu, ele pula a pessoa e avisa.

## Para pegar os números de um grupo

1. Abra o grupo no WhatsApp.
2. No menu, escolha **1 - Pegar os números de um grupo**.
3. A lista sai na pasta `grupos`.

## Para montar um grupo com uma planilha

1. No menu, escolha **4 - Montar um grupo com uma planilha**.
2. Digite o nome da planilha. Ela precisa da coluna `Telefone`.
3. Confira o resumo e digite `SELECIONAR`. O robô procura e seleciona cada pessoa.
4. No WhatsApp, confira quem foi selecionado, clique em **Avançar**, dê o nome e crie o grupo.

O robô nunca cria o grupo sozinho. Para desistir, clique em **Voltar** no WhatsApp.

Coloque só quem aceitou participar: denúncias podem bloquear o seu número.

## O que muda em cada situação

| Quero... | O que mudar na configuração |
|---|---|
| Mandar uma mensagem nova | `MENSAGEM` e um nome novo em `CAMPANHA` |
| Continuar um envio que parou | Nada, é só enviar de novo |
| Usar meu outro número | Trocar a conta no WhatsApp e mudar `NUMERO` |
| Mandar a mesma campanha, pelo outro número, para quem já recebeu | `REENVIAR_POR_OUTRO_NUMERO=sim` |
| Não incomodar quem já recebeu | `REENVIAR_POR_OUTRO_NUMERO=não` e o mesmo nome em `CAMPANHA` |
| Mandar para as pessoas de um grupo | `PLANILHA="grupos/Nome do Grupo.xlsx"` |
| Mandar para quem recebeu pelo número 1 | `PLANILHA="envios/numero 1.xlsx"` |

## Pastas

- `imagens`: coloque aqui as fotos.
- `grupos`: listas de números tiradas dos grupos.
- `envios`: quem recebeu mensagem, separado por número.
