# QuizTudar

Site: https://alexracnela-cpu.github.io/quiztudar/

Crie um quiz de múltipla escolha a partir de um tema escrito por você ou de arquivos em PDF, PowerPoint (.pptx) e Excel (.xlsx, .xls, .csv), e desafie seus amigos por link.

## Como funciona

- **Descreva um tema** (ex.: "Revolução Francesa para o 9º ano"), **envie arquivos**, ou faça os dois: com arquivos, o texto vira uma instrução (ex.: "foque no capítulo 2"). Depois escolha quantas questões quer (1 a 50), a dificuldade e o tempo por questão.
- **A IA** (Claude, da Anthropic) lê o material e escreve as questões, cada uma com 1 resposta certa e 3 erradas plausíveis.
- **No jogo**, as 4 opções aparecem em ordem aleatória. Se você errar, o app mostra a resposta certa e explica por que ela é a correta, indicando a fonte (arquivo, página ou slide).
- **Pontuação**: quanto mais rápido você acerta, mais pontos ganha. Acertos seguidos (🔥 sequência) dão até +500 pontos por questão.
- **Ordem aleatória**: cada jogador recebe as perguntas numa ordem diferente, e as alternativas também são embaralhadas.
- **Power-ups** (dá para desligar ao criar o quiz): cada jogador começa com 1 e ganha outro a cada 3 acertos seguidos (máximo de 3 na mão). Cada um vale só para a questão em que for usado:
  - ✂️ **50/50**: elimina 2 alternativas erradas.
  - ✖️2 **Dobro**: pontos em dobro se acertar.
  - ⏱️ **+15 s**: mais tempo (só em quizzes com tempo).
  - 🛡️ **Segunda chance**: se errar, tenta de novo valendo metade.
- **Partida ao vivo**: na tela do quiz, clique em **📡 Criar sala ao vivo**. Aparece um código de 6 números. Os amigos entram em **🎮 Entrar numa sala** (ou pelo link da sala), e os nomes aparecem na sua tela. Você clica em **🚀 Iniciar jogo**, e cada um responde no próprio ritmo, vendo a posição ao vivo. Você acompanha o progresso e os pontos de todos, e o jogo termina quando todos acabam (ou quando você clica em **⏹ Encerrar jogo**).
- **Desafiar amigos**: copie o link (já na tela inicial do quiz ou no fim do jogo) ou mande pelo WhatsApp. Os amigos não precisam de chave da API.
- **Meus quizzes**: lista dos quizzes que você criou ou jogou neste navegador, com sua melhor pontuação. Dali você joga de novo, vê o ranking ou copia o link.
- **Ranking ao vivo** (opcional, com Supabase): todo mundo que joga pelo mesmo link entra no mesmo placar, que se atualiza sozinho, e os links ficam curtos. Sem o Supabase, o quiz e o placar vão dentro do link, e o amigo precisa devolver o link para você ver o placar atualizado.

## Publicar no GitHub Pages

1. Crie um repositório no GitHub e envie estes arquivos para ele.
2. No repositório, abra **Settings → Pages → Build and deployment → Source: Deploy from a branch**, escolha a branch `main` e a pasta `/ (root)`.
3. O site vai ficar em `https://<seu-usuario>.github.io/<nome-do-repositorio>/`.

## Ranking ao vivo (Supabase)

1. Crie uma conta grátis em https://supabase.com e um projeto novo.
2. No projeto, abra **SQL Editor → New query**, cole o conteúdo de [supabase.sql](supabase.sql) e clique em **Run**.
3. Em **Project Settings → API**, copie a **Project URL** e a chave **publishable** (ou **anon public**).
4. Cole os dois valores em [config.js](config.js) e publique.
5. Para as **partidas ao vivo**, rode também [supabase-ao-vivo.sql](supabase-ao-vivo.sql) no SQL Editor.

Os dois valores são públicos por natureza. O que protege o banco são as regras do supabase.sql: qualquer pessoa pode ler e adicionar quizzes e pontuações, mas ninguém consegue alterar nem apagar nada. Como o placar é aberto, alguém mal-intencionado conseguiria inserir uma pontuação falsa, o que é aceitável para jogar entre amigos.

## Chave da API

A chave da Anthropic só é necessária para **gerar** quizzes. Crie uma em https://console.anthropic.com/settings/keys e cole no app, em **⚙️ Chave da API**.

- A chave fica salva só no seu navegador (localStorage) e vai direto para a API da Anthropic.
- **Nunca coloque a chave no código nem no repositório.** Cada pessoa que gera quizzes usa a própria chave.
- Cada quiz custa alguns centavos de dólar (modelo `claude-opus-5-5`); o valor depende do tamanho dos arquivos.

## Rodar no seu computador

```bash
npx serve .
# abra o endereço que aparecer (ex.: http://localhost:3000)
```

## Limitações

- Arquivos `.ppt` antigos: salve como `.pptx` antes de enviar.
- PowerPoint: o app lê o texto dos slides e as notas do apresentador. Imagens dentro dos slides não são analisadas. Nos PDFs, a IA também enxerga imagens e gráficos.
- Tamanho total por envio: até 32 MB.
