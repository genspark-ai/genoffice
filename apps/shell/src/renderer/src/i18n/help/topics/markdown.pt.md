# O editor Markdown

O editor Markdown abre .md / .markdown — e .txt / .json, direto na visão de código — com código mais prévia renderizada.

- **Abrir**: a partir do Início ou de Arquivo ▸ Abrir…; também funciona a partir da linha de comandos.
- **Editar**: edição de texto simples; as extensões GFM (tabelas, listas de tarefas, rasurado, ligações automáticas) são renderizadas na pré-visualização.
- **Pré-visualização**: em tempo real; os recursos relativos, como imagens, são resolvidos ao lado do documento.
- **Salvar**: fiel byte a byte — o BOM, o CRLF e a presença de uma quebra de linha no fim do arquivo são preservados; um salvamento sem alterações não reescreve o arquivo.
- **Pesquisar e substituir**: o ctrl+F pesquisa no código; Substituir grava o resultado de volta.
- **IA**: botões prontos deixam o assistente reescrever, desenvolver ou traduzir o documento. Uma seleção pode ser ocultada da IA (veja o capítulo do painel de IA).

- **Navegação no cofre**: os `[[wiki links]]` resolvem e abrem como no Obsidian, com conclusão de notas após `[[` e `![[embeds]]`; os links com alias mostram apenas o alias, e o painel **Backlinks** junto com uma visão em grafo mapeiam as notas ligadas entre si.
- **Notas e marcas embutidas**: uma barra lateral **Tags** reúne cada `#tag` do cofre, os identificadores de bloco oferecem um link copiável para qualquer bloco, e as notas de rodapé (`[^label]` com definições `[^label]:`) e `==highlight==` completam as marcas na linha.

## A barra de ferramentas

Uma fila de botões por cima do editor (passe o cursor para ver as dicas):

![A barra de ferramentas do Markdown](img/md-toolbar.png)

- **Arquivo e histórico**: Salvar, Salvar Como…, Desfazer, Refazer, Localizar; o interruptor de **Salvamento automático** à direita grava as alterações periodicamente no disco.
- **Botão de IA**: abre o painel de IA; ao lado ficam as opções de reescrever / desenvolver / traduzir.
- **Estilo de parágrafo** (menu suspenso): alterna entre o texto do corpo e os vários níveis de título.
- **Formatação na linha**: **negrito**, _itálico_, ~~tachado~~, `código embutido`, ligação.
- **Listas**: lista com marcadores, lista numerada, lista de tarefas.
- **Inserir**: tabela, imagem, guia horizontal.
- **Propriedades**: insere ou salta para o bloco YAML front matter no topo do arquivo.
- **Estrutura**: salta pela hierarquia de títulos.
- **Ortografia**: liga ou desliga a verificação ortográfica deste documento.
- **Configurações de hospedagem de imagens**: imagens coladas ou arrastadas vão primeiro para o seu próprio armazenamento — compatível com S3 (R2/OSS/COS/MinIO), SM.MS ou GitHub — com a cópia local em assets como reserva.

- **Temas de papel e tamanho da página**: escolha um tema de documento integrado (Notion, Drake, Blubook, Nord, Newsprint) ou adicione os seus próprios arquivos CSS na pasta de temas, e selecione o tamanho do papel usado na impressão.

Três exemplos rápidos:

- **Título**: ponha o cursor nessa linha ▸ menu suspenso de estilo de parágrafo ▸ "Título 1".
- **Tabela**: clique **Inserir tabela** ▸ arraste para escolher o número de linhas e colunas ▸ escreva nas células; a pré-visualização renderiza-a de imediato.
- **Lista de tarefas**: selecione algumas linhas ▸ clique **Lista de tarefas** ▸ cada linha passa a `- [ ]` e aparece na pré-visualização como uma caixa de verificação.

## Exportação

Menu Arquivo, tudo local e tudo pergunta onde colocar o resultado:

- **Exportar como Word…** e **Exportar como PDF…** escrevem um .docx ou .pdf de verdade.
- **Exportar como imagens…** escreve um PNG por página em uma pasta que escolher.
- **Converter e abrir no Docs** converte para .docx e abre-o na guia Docs incorporado aqui no aplicativo — não é uma entrega a nada na nuvem, e a cópia convertida fica em uma pasta de cache que é limpa ao fim de cerca de uma semana.

## Vista de código-fonte

A faixa de opções traz um interruptor **Código-fonte** (localizado com o aplicativo). Ligue-o e o editor é substituído pelo Markdown em bruto: exatamente o texto que uma gravação escreve, nada embelezado, nada normalizado por baixo de si.

- **A edição é fiel byte a byte.** Uma gravação a partir da vista de código-fonte produz exatamente os mesmos bytes que uma gravação a partir do editor — o BOM, o CRLF e a presença de uma quebra de linha no fim sobrevivem todos.
- **É o mesmo documento.** Alterne para um lado e para o outro à vontade; a fonte é o próprio texto do editor, não uma cópia que seja preciso fundir.
- **A barra de formatação fica indisponível** enquanto a vista está aberta, porque a maioria desses botões insere construções do editor que só têm significado do lado renderizado. Reaparece quando fecha a vista.
- **.txt e .json** abrem aqui diretamente na visão de código: não há nada a renderizar, então o código _é_ o documento.
- **Quebrar linhas**: o cabeçalho da vista de código-fonte traz um interruptor **Quebrar linhas** para recolher linhas longas dentro do painel em vez de rolar lateralmente. Vem desligado por padrão para que o Markdown com quebras manuais, as tabelas e o código mantenham o layout; a escolha fica gravada em `markdown-settings.json`, e ligá-lo altera apenas a forma como o texto é exibido — ao salvar, as quebras de linha próprias do arquivo são mantidas.
