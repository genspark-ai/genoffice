# Configurações, idioma, tema e integrações MCP

## Abrir as configurações

A linha da conta no canto inferior esquerdo da tela Início abre o painel de configurações (mostra Entrar quando não tem sessão iniciada). O painel tem seis seções: Conta, Modelo de IA, Mídia e busca de IA, Geral, Integrações e Sobre.

![Configurações ▸ Geral, onde vivem o idioma, o tema, o salvamento automático e o interruptor das estatísticas de utilização](img/settings-general.png)

A configuração dos modelos tem o seu próprio artigo; em **Mídia e busca de IA** liga, por cada fornecedor, a geração de imagens, a análise de imagens, a análise de vídeo, a busca na web e a pesquisa de arquivos locais.

## Idioma

- As configurações oferecem **23 idiomas de interface**: inglês, chinês simplificado, japonês, coreano, francês, alemão, espanhol, tailandês, indonésio, russo, árabe, português, italiano, polonês, tcheco, neerlandês, malaio, hebraico, híndi, chinês tradicional, vietnamita, turco e húngaro.
- A troca aplica-se de imediato e persiste; e a barra de menus do sistema é reconstruída com o novo idioma.

## Tema

Claro / Escuro / Seguir o Sistema. O modo Seguir o Sistema acompanha a aparência do sistema operacional, e os editores mudam de aparência em sincronia sem cintilação.

## Geral

- **Enviar estatísticas de uso anônimas** — ativado por padrão. Usa o Google Analytics 4 e envia o seu IP público e metadados de transporte; o conteúdo dos documentos e os nomes de arquivos nunca são coletados, e cada evento transporta apenas um tipo como «aberto um .docx». Pode desativá-lo aqui a qualquer momento.
- **Posição da barra lateral de IA** (esquerda ou direita), **Tamanho do texto do painel de IA** e **Verificação ortográfica no chat de IA**.
- **Abrir o painel de IA em novos documentos** — desativado, um novo documento começa com o painel recolhido, a um clique de distância.
- **Salvar automaticamente todos os documentos** ativa a gravação automática por padrão em todos os editores; continua a poder desativá-la para uma janela.
- **Pastas excluídas** — os arquivos nessas pastas ficam fora de recentes, pesquisa e restauração de sessão.
- **Unidade de medida** é definida uma única vez para todo o aplicativo e seguida por cada editor; a pastilha flutuante de edição por IA sobre uma seleção pode ser ocultada, e os documentos e a posição da janela da última sessão são restaurados ao iniciar.
- **Local de salvamento** com o botão **Alterar** e **App padrão para documentos do Office** para reservar .docx / .xlsx / .pptx ao GenOffice.

## Mídia e busca de IA

Não são interruptores — cada capacidade escolhe o fornecedor que a serve, e a chave e o URL base de um fornecedor são introduzidos uma vez e compartilhados:

- **Busca na web**, **Geração de imagens**, **Análise de imagens** e **Análise de vídeo**, cada uma com um fornecedor, um modelo, uma chave e um URL base.
- A **busca de arquivos local** roda nesta máquina. Abaixo dela, o **reranking de busca Jev** vem **desligado por padrão**. Ao ligar, os trechos dos 20 primeiros acertos locais — até 1.200 caracteres por documento, mais nomes de arquivos e pastas — vão para o endpoint de decisão escolhido (Jev via OpenRouter ou TypeSafe, Perplexity, Liquid AI d1, Cloudflare, um motor local ou URL própria) para reordenar por relevância. Desligado, nada sai do aparelho.

## Sobre

- **Versão**, a ligação do projeto ao GitHub e um botão **Dar uma estrela no GitHub**.
- **Canal de atualização**: Estável ou Beta. Alterá-lo tem efeito imediato e verifica se existe uma atualização; não reverte uma instalação Beta para Estável.

## Associações de aplicativos padrão

As Configurações podem registrar o GenOffice como o aplicativo que abre arquivos .docx / .xlsx / .pptx / .pdf e semelhantes (registro de aplicativo padrão no sistema; confirme quando for solicitado).

## Avisos de software de terceiros e atualizações

- Ajuda ▸ Avisos de software de terceiros: o inventário completo das licenças de código aberto que acompanha o aplicativo.
- Ajuda ▸ Procurar atualizações…: inicia uma verificação manual; e se houver uma versão mais recente, o GenOffice propõe a instalação.

- **Atualizações discretas**: as atualizações podem ser baixadas em segundo plano e instaladas ao sair, ou as verificações automáticas de atualização podem ser desligadas por completo.

## Entrar na Genspark

- O acesso (nas Configurações ou na lista de projetos na nuvem) usa um fluxo de **código de dispositivo**: o GenOffice mostra um código e abre o início de sessão no navegador; e a partir daí o processo prossegue sozinho.
- O início de sessão serve apenas para: a lista de projetos na nuvem e os modelos hospedados da Genspark. Sem ele, todas as funcionalidades locais e os modelos personalizados continuam a funcionar.
- Sair da conta pede confirmação primeiro e depois desconecta todas as funções de IA ligadas à conta Genspark (projetos na nuvem e modelos hospedados); as funções locais continuam funcionando.

## Integração MCP (para usuários avançados / clientes de IA)

**Integrações** é o painel que liga o GenOffice a um agente de programação, e tem o seu próprio artigo: Ligar um agente de programação. A versão curta — escolha um caminho (a linha de comandos, ou MCP), siga essa seção e depois inicie uma conversa nova e pergunte.

![Configurações ▸ Integrações: os três passos, depois as linhas de competências e as opções de MCP](img/settings-integrations.png)

Em **Servidor HTTP local**, o aplicativo também pode arrancar o servidor por si — um interruptor de ativação e uma porta —, enquanto **Avançado** acrescenta o URL de verificação de integridade e o arquivo de registro, em vez de o deixar ao assistente. Escuta apenas em localhost.

## Folha de referência da linha de comandos

| Comando            | O que faz                    |
| ------------------ | ---------------------------- |
| `genoffice <file>` | abrir um arquivo             |
| `genoffice mcp`    | iniciar o servidor MCP local |
| `genoffice --help` | todos os comandos e opções   |
