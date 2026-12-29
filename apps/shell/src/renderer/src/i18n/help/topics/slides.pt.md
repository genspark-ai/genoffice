# Slides: apresentações

O Slides é o editor parecido com o PowerPoint: lê e escreve.pptx de verdade.

## A interface

- **Faixa de opções**: a guia Página Inicial traz inserção e formatação (caixa de texto/forma/imagem/tabela/gráfico), fonte e parágrafo, e alinhar e dispor (ordem z, alinhamento, distribuir).
- **Faixa de miniaturas** (à esquerda): clique para mudar, arraste para reordenar, e um menu de contexto para novo/duplicar/excluir.
- **Tela**: edição WYSIWYG; arrastar, alças de dimensionamento, guias.
- **Anotações**: notas do orador para cada slide, mantidas nos fluxos de exportação.

## Guias da faixa de opções

A faixa de guias (no macOS começa em Página Inicial; o Windows acrescenta a guia Arquivo):

- **Página Inicial**: inserção e formatação — caixa de texto, formas, imagens, tabelas, gráficos; fonte e parágrafo; alinhar e dispor (ordem z/alinhamento/distribuir); layout.
- **Inserir**: caixa de texto, tabela (pode escolher linhas e colunas), imagens, número de página, um botão de salto (clique durante a apresentação para saltar para um slide) e mais.
- **Desenhar**: a **caneta** (desenhe à mão no slide, salvo como tinta na página) e o **marca-texto** (translúcido, com traços mais grossos), com espessura da caneta; clicar outra vez na ferramenta cancela-a.
- **Design**: temas, esquema de cores e plano de fundo; mestres e layouts.
- **Transições**: escolha uma transição para o slide atual (surge na apresentação do PowerPoint), com Aplicar a Todos; Nenhuma remove-a.

![A guia Transições](img/slides-transitions.png)

- **Animações**: efeitos de entrada e de ênfase para a forma selecionada, **caminhos de movimento** (mover ao longo de um caminho); **Visualizar** reproduz as animações do slide na tela; Nenhuma remove-as.

![A guia Animações](img/slides-animations.png)

Experimente: selecione a caixa de texto do título ▸ guia Animações ▸ escolha um efeito de entrada ▸ **Visualizar** reproduz-o na tela.

- **Apresentação de Slides**: apresentar do início ou do slide atual, além das definições da apresentação.
- **Revisão**: **novo comentário** no slide atual (gravado no pptx e visível no PowerPoint).
- **Exibir**: **Normal** (miniaturas + tela), **Estrutura** (navegar e saltar pelo texto), **Classificação de Slides** (visão em grade, clique duplo para editar), **Modo de Exibição de Leitura** (tela inteira, página a página; Esc sai); além disso **Slide Mestre**, **Modo de Exibição do Apresentador**, **Apresentação Personalizada** e **Ocultar Slide**, e interruptores para **Régua**, **Linhas de Grade**, **Guias**, **Anotações** e o **Painel de Miniaturas**. Reduzir/ampliar/100 % e **Ajustar à Janela** também ficam aqui.
  - Esses interruptores são por sessão — voltam ao valor padrão quando reabre o aplicativo. As exceções são as que não quereria perder: as posições das **guias** são salvas com a apresentação, e o painel de miniaturas recorda a sua largura.
  - **Apresentação Personalizada** escolhe que slides uma sessão de quiosque reproduz, e é salva com a apresentação.

## Menus de contexto

O menu depende de onde clicou com o botão direito:

- **Sobre a tela vazia**: novo slide (pode escolher o layout), recortar/copiar/colar o slide (também **colar como imagem** e **colar mantendo a formatação de origem**), duplicar/excluir/ocultar o slide, **adicionar seção** (antes), renomear/mover para cima/mover para baixo/remover/recolher tudo/expandir tudo da seção, **formatar plano de fundo** / **substituir imagem de fundo**, repor o layout do slide.
- **Sobre um elemento selecionado**: editar o texto, a hiperlink, o tamanho e a posição, **alinhar** (à esquerda/centrar horizontalmente/à direita/ao topo/centrar verticalmente/na base) e distribuir na horizontal e na vertical, trazer para a frente / enviar para trás, agrupar/desagrupar/reagrupar, inverter horizontalmente/verticalmente, cortar imagem / substituir imagem / salvar como imagem, alterar a forma, **definir como forma padrão**, editar pontos; os elementos de texto recebem também negrito/itálico/sublinhado/marcadores/numeração.
- **Sobre uma tabela selecionada**: inserir linhas/colunas (acima/abaixo/esquerda/direita), eliminar linhas/colunas, mesclar / mesclar à direita / mesclar para baixo, dividir célula, **sombreamento da célula**, ancoragem do conteúdo na célula (topo/centro/base).

## Conteúdo

- Caixas de texto, formas (preenchimento/contorno/sombra), imagens (cortar/substituir), tabelas, gráficos (colunas/barras/linha/pizza, com dados editáveis).
- Mestres e layouts: unificam fontes, marcadores e planos de fundo; os slides novos herdam o layout escolhido.
- As cores e fontes do tema seguem o tema.

- **Tamanho do slide e mestre**: formatos de papel A4/A3, orientação retrato e tamanhos de slide personalizados; o mestre de slides tem a sua própria faixa de edição para caixas de texto, formas e linhas, e os folhetos com 4 ou 9 slides oferecem uma opção de ordem dos slides.

## Geração com IA

- O cartão AI Slides no Início: dê um tema ou um esquema e a IA monta a apresentação inteira; se a geração na nuvem falhar, o sistema recorre à geração local.
- Continue a ajustar com o painel de IA depois disso.
- Clique direito em uma seleção de texto ou em um elemento imagem/vídeo/áudio ▸ **Ocultar a seleção da IA** tira-o da vista do modelo (detalhes no capítulo do painel de IA); um slide com conteúdo oculto pula a checagem automática por captura.

## Apresentar e exportar

- **Exportar como PDF**: rasterização página a página em uma janela oculta, com progresso e um fiscalizador de tempo para apresentações grandes.
- Exportação de imagens: PNG por página.
- **Apresentação de Slides ▸ Gravar** narra a apresentação slide a slide; as apresentações podem conter modelos 3D reais que giram no editor, e a exportação de imagens oferece JPG além de PNG.
- Apresentação em tela inteira onde a versão a disponibilize.

## Salvar

Ida e volta completas em.pptx: as páginas não tocadas permanecem byte a byte iguais; as anotações, os mestres e os comentários persistem.
