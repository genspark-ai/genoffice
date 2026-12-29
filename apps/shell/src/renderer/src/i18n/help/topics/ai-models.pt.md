# Modelos de IA e configurações

## Provedores e modelos

Os modelos e as chaves configuram-se nas Configurações (a linha da conta no canto inferior esquerdo da tela Início):

![A janela de configurações](img/settings-general.png)

- **Genspark hospedado**: entre (com o fluxo de código de dispositivo) e use — sem configuração nenhuma.
- **Endpoints personalizados (BYOK)**: em Configurações ▸ Modelo de IA indicam-se a URL base e a chave de API de cada protocolo — o compatível com OpenAI, Anthropic, Gemini, DeepSeek, DashScope (qwen) e outros. As chaves ficam salvas no arquivo de configurações do aplicativo nesta máquina e são enviadas apenas nos cabeçalhos dos pedidos. Atlas Cloud está entre os protocolos embutidos.
- Pode escolher um modelo diferente para cada capacidade: conversação/geração, geração de imagens, análise de imagens.
- **MiniMax H3-Image** e **MiniMax H3-Image Highspeed** estão disponíveis para gerar imagens ao lado do image-01 (até 16 imagens de referência por edição).
- **Esforço de raciocínio e novos modelos**: esforço de raciocínio por modelo (incluindo DeepSeek) e o protocolo OpenAI Responses para endpoints personalizados; provedores como MiniMax, SiliconFlow, PPIO, Stability AI, FLUX e SearchApi, com modelos como Hy4, Ling 3.x e Kimi K3.1 Pro.
- **Testar conexão**: confirma que o endpoint está acessível e que o modelo está visível, antes de salvar.
- A URL base pode trazer um caminho e uma cadeia de consulta (ao estilo de gateway); e o caminho do endpoint é acrescentado corretamente.

## Integração com a CLI (estilo Codex)

- As Configurações aceitam o caminho de um programa CLI local (diretórios de casa não ASCII e o prefixo ~ funcionam; o ~ é expandido automaticamente); o Detectar automaticamente sonda os modelos que esse CLI disponibiliza.
- A validação verifica apenas a existência — não há restrições de conjunto de caracteres.

## Quando as alterações passam a vigorar

- As alterações de modelo e de endpoint aplicam-se de imediato; uma conversa em curso mantém a configuração antiga até ao turno seguinte.
