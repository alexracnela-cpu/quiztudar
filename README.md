# QuizTudar

Site: https://alexracnela-cpu.github.io/quiztudar/

Crie um quiz de múltipla escolha a partir de um tema escrito por você ou de arquivos em PDF, PowerPoint (.pptx) e Excel (.xlsx, .xls, .csv), e desafie seus amigos por link.

## Como funciona

- **Descreva um tema** (ex.: "Revolução Francesa para o 9º ano"), **envie arquivos**, ou faça os dois: com arquivos, o texto vira uma instrução (ex.: "foque no capítulo 2"). Depois escolha quantas questões quer (1 a 50), a dificuldade e o tempo por questão.
- **A IA** (Claude, da Anthropic) lê o material e escreve as questões, cada uma com 1 resposta certa e 3 erradas plausíveis.
- **No jogo**, as 4 opções aparecem em ordem aleatória. Se você errar, o app mostra a resposta certa e explica por que ela é a correta, indicando a fonte (arquivo, página ou slide).
- **Pontuação**: quanto mais rápido você acerta, mais pontos ganha.
- **Desafiar amigos**: no final, copie o link ou mande pelo WhatsApp. O link carrega o quiz e o placar. Seu amigo joga o mesmo quiz, entra no placar e pode mandar o link atualizado de volta. Os amigos não precisam de chave da API.

## Publicar no GitHub Pages

1. Crie um repositório no GitHub e envie estes arquivos para ele.
2. No repositório, abra **Settings → Pages → Build and deployment → Source: Deploy from a branch**, escolha a branch `main` e a pasta `/ (root)`.
3. O site vai ficar em `https://<seu-usuario>.github.io/<nome-do-repositorio>/`.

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
