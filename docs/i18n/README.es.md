<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice: la suite ofimática de IA de código abierto con Docs, Sheets, Slides, PDF, Markdown y HTML, con un panel de IA integrado" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>La primera suite ofimática de IA de código abierto completa del mundo.</b><br>
Archivos Word, Excel, PowerPoint y PDF, editados por ti y tu IA, guardados de nuevo en los formatos reales.</p>

<p align="center"><b>Novedad:</b> <a href="#voice-control"><b>control por voz — como OpenAI Skydive, pero de código abierto</b></a>.<br>
Di un comando y edita el archivo real, en Mac, Windows y Linux. Desactivado por defecto.</p>

<p align="center"><b>Novedad:</b> <a href="#narrated-video"><b>diapositivas que se presentan solas — vídeo narrado y cortometraje</b></a>.<br>
Una presentación se convierte en un vídeo que guía a quien lo ve, con una voz predefinida o con la tuya. Cada frase sigue siendo editable.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="Licencia: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Última versión"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Descargas"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="Estrellas de GitHub"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Sigue a @merrickbuilds en X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <b>Español</b> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Descargar</b></a> ·
  <a href="#voice-control"><b>Control por voz</b></a> ·
  <a href="#narrated-video"><b>Vídeo narrado</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Sitio web</b></a> ·
  <a href="https://genoffice.ai/join"><b>Comunidad</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Privacidad</b></a>
</p>

GenOffice es una alternativa gratuita y de código abierto a Microsoft Office
para macOS, Windows y Linux. Abre y guarda archivos nativos `.docx`, `.xlsx`
y `.pptx`, edita PDF, Markdown y HTML, y coloca un agente de IA junto a cada
documento: no un chat pegado a un lado, sino un editor que lee el archivo,
hace el cambio y te muestra exactamente qué tocó. Los archivos ODF
(`.odt`, `.ods`, `.odp` y las plantillas `.ott`/`.ots`/`.otp`) se abren como
copias OOXML editables, igual que los archivos antiguos `.doc`/`.dot` de
Word, `.xls` de Excel 97 y `.ppt` de PowerPoint 97–2003 y los documentos de
Hancom (`.hwp`, `.hwpx`); las importaciones son de solo apertura — al guardar
se escribe OOXML, nunca el formato de origen.

- **Formatos reales, con preservación de bytes.** Solo se reescribe lo que
  editas. Todo lo demás en el archivo se conserva byte por byte, así que los
  documentos siguen funcionando en Word, Excel y PowerPoint.
- **IA que puedes revisar.** Los cambios llegan como cambios con seguimiento
  y diffs con reversión de un clic. Las hojas de cálculo obtienen fórmulas en
  vivo, no números pegados. Las presentaciones y páginas se generan en el
  lienzo y siguen siendo totalmente editables. Oculta una selección de Docs o
  un rango de celdas de Sheets al modelo y la IA solo ve un marcador de
  posición con nombre; las palabras originales siguen en el archivo y vuelven.
  La ocultación cubre la IA de esta app — la CLI, las herramientas MCP y la
  exportación sin interfaz leen el archivo directamente y siguen viendo estas
  palabras.
- **Local por diseño.** Los archivos se abren, editan, guardan y convierten
  en tu equipo. PDF → Word / Excel / PowerPoint, Markdown → Word y HTML →
  Word se ejecutan todos en el dispositivo. Solo las llamadas de IA salen de
  tu equipo, hacia el proveedor que elijas.
- **Encuentra archivos por lo que dicen.** La pantalla de inicio busca en los
  nombres, las carpetas y el texto completo de tus archivos `.docx`, `.xlsx`,
  `.pptx`, PDF, Markdown y HTML a partir de un índice SQLite local, CJK
  incluido. Opcionalmente, los primeros resultados se reordenan con
  **[TypeSafe Jev](https://typesafe.ai/)**, el modelo de juicio System One,
  para que el archivo que responde a tu pregunta aparezca primero.
- **Pregunta a tus archivos, con fuentes.** Marca con estrella un conjunto de
  documentos y **Ask AI**, en la pantalla de inicio, responde preguntas sobre
  todos ellos citando el archivo que respalda cada afirmación, para que
  puedas abrirlo y comprobarlo.
- **Tus claves o ninguna.** Inicia sesión con Genspark y olvídate de las
  claves, o usa tu propia clave para Claude, OpenAI, Gemini, DeepSeek, Kimi,
  GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper,
  Cheaper Inference, Atlas Cloud, o cualquier endpoint compatible con OpenAI,
  servidores locales incluidos.
- **Háblale.** Control por voz, en la línea de OpenAI Skydive y
  de código abierto: di "make a three-slide deck from this" o "undo that" y
  GenOffice edita el archivo abierto. Desactivado por defecto — consulta
  [Control por voz](#voice-control).
- **Envía la charla, no solo las diapositivas.** Slides escribe un guion para
  cada diapositiva, le pone voz y exporta un vídeo con subtítulos y un puntero
  sobre aquello de lo que se habla — o recompone la presentación en un
  cortometraje. Consulta [Diapositivas que se presentan
  solas](#narrated-video).
- **Automatizable y listo para agentes.** La app incluye una línea de comandos
  `genoffice` y un skill para Claude Code, Codex, Cursor, Gemini CLI, GitHub
  Copilot, OpenCode y Windsurf, de modo que un agente de programación puede
  crear, convertir, leer y editar archivos Office reales en tu equipo sin
  abrir una ventana.

**Consíguelo:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon e Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 y Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
detalles y requisitos en [Download](#download).

## <a id="voice-control"></a>Control por voz — como OpenAI Skydive, pero de código abierto

**Dilo, y GenOffice lo hace — en el archivo real.** Skydive mostró cómo puede
ser hablarle a tu ordenador. GenOffice lleva la misma idea a una suite ofimática
cuyo código fuente puedes leer: di un comando y edita el documento abierto, crea
uno nuevo a partir de él y deshace el último paso cuando dices "undo that".

<img src="../assets/readme/voice-control-motion.webp" alt="El vídeo del control por voz de GenOffice reproducido como un bucle mudo: el control por voz se activa en Ajustes, un comando hablado pone en rojo las celdas de septiembre superiores a 100.000 y otro lo deshace, se crea una presentación a partir del libro y su título se agranda y se vuelve azul, se dibuja un diagrama de flujo en una pizarra, y se crea, se renombra y se cambia de color la landing page de una cafetería" width="100%">

Todo lo que aparece en el vídeo es una grabación de la app ejecutando el
comando del subtítulo; las esperas están aceleradas y un script envió los
comandos a la ventana de voz.

- **"Give every September figure above one hundred thousand a red background."**
  Un formato condicional llega a la hoja. **"Undo that."** — y desaparece.
- **"Make a three-slide deck from this."** El libro se entrega a Slides y
  vuelve como un `.pptx` editable. **"Make the title bigger and turn it blue."**
  El título cambia en la diapositiva que tienes delante.
- **"Open a whiteboard and draw our order approval flow."** Una pizarra nueva,
  con el diagrama de carriles en ella.
- **"Make a landing page for a small neighborhood coffee shop."** Se escribe una
  página, y después **"Change the shop name to Blue Door Coffee."** y
  **"Make the buttons green."** la siguen editando.

|                   | Control por voz de GenOffice                                              | OpenAI Skydive                 |
| ----------------- | ------------------------------------------------------------------------- | ------------------------------ |
| Funciona en       | macOS, Windows, Linux                                                     | macOS (Windows en preparación) |
| Código fuente     | Abierto, Apache-2.0                                                       | Cerrado                        |
| Acceso            | App gratuita; inicia sesión con Genspark o usa tus propios modelos        | ChatGPT Pro y Business Premium |
| Sobre qué trabaja | El documento abierto en GenOffice y otras aplicaciones en macOS y Windows | Las aplicaciones de tu Mac     |

**Desactivado por defecto.** Actívalo en
**Settings › Voice**; aparece un botón de
micrófono en la barra de pestañas. Habla, o escribe el mismo comando en la
ventana de voz. Cuando has iniciado sesión en Genspark, tu voz y el comando se
envían a Genspark para reconocerlos y ejecutarlos; si no, indica tus propios
modelos en **Settings › Voice › Voice control models**. El modelo decide cómo
ejecutar cada comando, así que la misma frase no siempre sigue el mismo camino —
di "undo that" cuando un paso no sea lo que querías. Manejar otras aplicaciones
requiere los permisos de accesibilidad y de grabación de pantalla del sistema y
está disponible en macOS y Windows.

## <a id="narrated-video"></a>Diapositivas que se presentan solas — vídeo narrado y cortometraje

**Una presentación que envías llega sin ti. Ahora puede llevar la charla
consigo.** Slides escribe lo que diría un presentador en cada diapositiva, le
pone voz frase a frase y exporta un `.mp4` en el que la presentación aparece
presentada: subtítulos bajo la diapositiva y un puntero sobre el gráfico, la
cifra o la línea de la que habla cada frase. Envíaselo a un cliente antes de la
llamada, al compañero que se perdió la reunión, o publícalo — nadie tiene que
sentarse a grabar nada.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Un bucle mudo de GenOffice Slides creando un vídeo narrado de una presentación de lanzamiento de ocho diapositivas para una cafetera de espresso inventada llamada Brio One: en los ajustes de narración se eligen una voz predefinida, el puntero de cursor y música suave, se reescribe una frase del guion de una diapositiva y solo a esa frase se le vuelve a poner voz, se exporta el vídeo, el vídeo terminado muestra un cursor que se mueve hacia aquello de lo que habla cada frase, con la frase como subtítulo, y un cortometraje hecho a partir de la misma presentación muestra sus cifras clave" width="100%">

Todo lo que aparece en el bucle es una grabación de la app; las esperas están
aceleradas y el bucle no tiene sonido.

- **Un guion, no una caja negra.** El guion de cada diapositiva está a su lado,
  en el panel Script. Reescribe una frase, añade otra, apúntala a otro elemento
  o pide a la IA que reescriba una diapositiva — solo se vuelve a poner voz a
  las frases que han cambiado.
- **Una voz predefinida, o la tuya.** Elige una de las voces predefinidas en
  varios idiomas, o la voz que grabaste en **Settings › Voice**. Elige la
  velocidad, cómo señala el vídeo — un cursor, un recuadro de resaltado o un
  foco —, si se muestran los subtítulos y la música de fondo.
- **Dos tipos de vídeo a partir de una misma presentación.** El **vídeo
  narrado** recorre las diapositivas tal como tú las presentarías, para cuando
  lo que importa es el contenido. El **cortometraje** recompone toda la
  presentación en entre 20 y 40 segundos de animación con banda sonora, para
  cuando la presentación tiene que ganarse primero la atención.
- **Sigue siendo una presentación.** El guion y la narración se guardan en el
  `.pptx`, así que el archivo se sigue abriendo, editando y presentando como
  diapositivas.

Ambos están en la pestaña **Video** de Slides: **Create Narrated Video** y
luego **Export Video**; o **Generate short film**. Las voces requieren iniciar
sesión en Genspark, y el cortometraje lo escribe el modelo configurado en el
panel de IA. Desde un terminal o un agente,
`genoffice slides narrate deck.pptx` pone voz a una presentación de la misma
manera — consulta
[Línea de comandos y skill de agente](#command-line-and-agent-skill).

## Demo

Siete apps, un solo panel de IA, una búsqueda de archivos reordenada por
TypeSafe Jev, un Ask AI que responde a partir de tus archivos marcados con
estrella citando las fuentes, y una línea de comandos para tu agente de
programación. Cada captura es la app real en macOS, con la IA impulsada por
el prompt que puedes leer en el panel.

### 1 · Docs — abre y edita `.docx` con una IA que puedes revisar

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs mostrando una página de informe anual a dos columnas con una imagen de portada a todo lo ancho, una tabla de KPI con sombreado, encabezado y pie de página, con un zoom del 80% y el panel de IA contraído"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: una descripción general de la empresa con una imagen de banner; la IA ajustó la sección Overview e insertó una nueva sección con viñetas, y el panel ofrece deshacer el cambio con un solo clic"></td>
</tr>
<tr>
<td><b>Abre el archivo tal como lo compone Word</b> — secciones a dos columnas, imágenes a sangre completa, tablas con sombreado, encabezados y pies de página, con la paginación calculada según las métricas de línea de Word. Los estilos, comentarios, cambios con seguimiento, ecuaciones, trazos de tinta y controles de contenido se conservan intactos en el ida y vuelta. Una pestaña <b>Mailings</b> convierte el documento en una plantilla de combinación de correspondencia: elige una lista de destinatarios en <code>.xlsx</code> o <code>.csv</code>, inserta auténticos <code>MERGEFIELD</code>, previsualiza registro por registro y combina todo en un solo documento o en un <code>.docx</code> por registro.</td>
<td><b>Pide el cambio</b> — la IA lee los bloques que necesita, reescribe la sección Overview e inserta una nueva sección con viñetas. Cada turno de la IA es una instantánea que puedes revertir; con <b>Track changes</b> activado, los cambios llegan como revisiones al estilo Word. Pide mejor un mapa mental y la respuesta es un diagrama interactivo de todo el documento: ramas que se pliegan, zoom y desplazamiento, un clic en un nodo lanza una pregunta de seguimiento, y las citas saltan de vuelta al bloque del que proceden.</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` con fórmulas y gráficos en vivo, no números pegados

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: la IA añadió una hoja Summary con ingresos por región y categoría usando fórmulas SUMIF, además de un gráfico de columnas, e informa de 43 cambios aplicados con un botón para deshacer"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: al preguntar qué región lideró los ingresos del segundo trimestre, la IA responde Europa con el desglose por categoría y cita las celdas que usó como enlaces, junto a la hoja Orders"></td>
</tr>
<tr>
<td><b>Créala</b> — a partir de una sola frase, el agente añade una hoja Summary con auténticas fórmulas <code>SUMIF</code> por región y categoría, inserta un gráfico de columnas y aplica los 43 cambios como un único lote que se puede deshacer.</td>
<td><b>Pregúntale</b> — las preguntas sobre el libro se responden con el razonamiento y las celdas exactas usadas, presentadas como citas en las que se puede hacer clic. Por debajo: un motor <code>.xlsx</code> en Rust desarrollado internamente, tablas dinámicas, segmentaciones de datos, formato condicional, trazado de fórmulas e imágenes incrustadas en las celdas como valores enriquecidos nativos de Excel — Excel las vuelve a abrir aún dentro de la celda. Las notas de celda pueden llevar una imagen, que se muestra bajo la ventana emergente de la nota.</td>
</tr>
</table>

### 3 · Slides — de un prompt a una presentación `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="Time-lapse de GenOffice Slides generando el deck para inversores de Aurora Home: la IA planifica la narrativa en el panel, las diapositivas aparecen una tras otra en el lienzo, y el deck terminado concluye con la propuesta final" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: la diapositiva de portada de una presentación para inversores de Aurora Home generada por IA en el lienzo, con la instrucción original de una línea y el resumen de la IA de lo que construyó en el panel"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: la diapositiva de cierre diseñada de la misma presentación de 11 diapositivas, con la tira de miniaturas a la izquierda y el panel de IA resumiendo el hilo narrativo"></td>
</tr>
<tr>
<td><b>Con una sola línea</b> — «Crea una presentación de 10 diapositivas para inversores de Aurora Home…». GenOffice planifica el hilo narrativo, investiga las cifras y redacta cada diapositiva en el lienzo como un auténtico <code>.pptx</code>.</td>
<td><b>Una presentación terminada</b> — once diapositivas diseñadas con tipografía e imágenes consistentes y una llamada a la acción de cierre; sigue editando con patrones, diseños, guías inteligentes y recorte no destructivo, o pide al panel que reestilice, reescriba y reordene. Inserta un <code>.glb</code> y es un modelo 3D real: gíralo arrastrando en el editor, se guarda de la forma en que PowerPoint guarda el 3D y sigue siendo 3D en PowerPoint.</td>
</tr>
</table>

**Slide Show → Record** narra la presentación diapositiva a diapositiva, con
pausa y reanudación. La narración y los tiempos de avance automático que mide
se guardan en el `.pptx`, y PowerPoint los reproduce de la misma manera. Si
prefieres que la presentación se narre por ti, consulta [Diapositivas que se
presentan solas](#narrated-video).

### 4 · PDF — edita texto de PDF directamente, convierte PDF a Word en el dispositivo

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: el modo Editar texto resalta el contorno de cada bloque de texto de la página para editarlo directamente, mientras el panel de IA responde una pregunta sobre el informe con citas de página"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs mostrando un documento de Word convertido localmente a partir del PDF de la revisión trimestral de Helios, abierto en una segunda pestaña junto al PDF original"></td>
</tr>
<tr>
<td><b>Edita dentro de la página</b> — el modo Edit text resalta el contorno de cada bloque de texto para volver a escribirlo directamente; el flujo de contenido se reescribe mediante PDFium con las fuentes originales, sin recurrir a una anotación que tapa el texto. Pregunta a la IA sobre un informe extenso y obtén respuestas con citas de página.</td>
<td><b>Convierte en el dispositivo</b> — <b>PDF Converter → PDF to Word</b> produce un <code>.docx</code> editable que se abre en Docs junto al original, con los encabezados, filas de estadísticas y párrafos intactos. Los destinos Excel y PowerPoint funcionan igual; las páginas escaneadas pasan por el OCR del sistema.</td>
</tr>
</table>

### 5 · HTML — un generador de páginas e interfaces con IA, primero el brief de diseño

Indica para qué es la página y para quién es. La IA propone primero un
**brief de diseño** — el gancho, la paleta, la tipografía y las direcciones
de estilo — y luego construye un único archivo `.html` autocontenido
siguiendo esos tokens.

<img src="../assets/readme/html-restyle-motion.webp" alt="Time-lapse de GenOffice HTML rediseñando la landing page de Lumen: una sola solicitud de Restyle en el panel convierte la página oscura de Midnight Studio en la cálida versión Solar Daybreak, mientras cada sección y todo el contenido permanecen intactos" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: una landing page generada para una lámpara de escritorio solar en la dirección de estilo oscuro Midnight Studio, mostrada en la vista previa en vivo con el panel de IA resumiendo la página que acaba de construir"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="La misma landing page de Lumen reestilizada por la IA en la cálida dirección Solar Daybreak: fondo tipo papel, titulares con tipografía serif y un acento naranja, conservando todas las secciones y todo el texto"></td>
</tr>
<tr>
<td><b>Generada a partir de un prompt</b> — un hero llamativo, tarjetas de funciones, precios y un formulario de lista de espera para Lumen, construido en la dirección Midnight Studio. Haz clic en cualquier elemento para reestilizarlo, doble clic para editar el texto, o cambia a la vista de código de CodeMirror.</td>
<td><b>El mismo diseño, otra dirección</b> — una sola solicitud de <b>Restyle</b> cambia los tokens del brief y la página se adapta: papel cálido, serif editorial, acento naranja sol, sin reescribir nada. Preséntala en pantalla completa, o expórtala como PDF o como un documento de Word nativo y editable.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: una interfaz de panel personal generada para una diseñadora freelance en un estilo lino cálido, con una barra lateral izquierda, un saludo en tipografía serif y cuatro tarjetas de métricas"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: un informe de datos generado sobre el mercado de vehículos eléctricos en estilo periódico (broadsheet), con una cabecera serif, una cifra destacada de 17,3 millones y una fila de estadísticas"></td>
</tr>
<tr>
<td><b>Maquetas de interfaz</b> — la plantilla inicial «personal dashboard» convierte una persona en un diseño funcional: barra lateral izquierda, saludo, minigráfico de horas facturables, tarjetas de facturas y utilización, todo en HTML real que puedes entregar a un desarrollador.</td>
<td><b>Historias de datos</b> — la plantilla inicial «data report» construye un periódico editorial: cabecera serif, una cifra destacada, una fila de estadísticas separada por una línea, gráficos SVG en línea y una nota metodológica.</td>
</tr>
</table>

### 6 · Markdown — un editor de bloques sobre `.md` plano, con Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: un párrafo seleccionado muestra un popover de Ask AI con una instrucción escrita y chips de sugerencia como Polish, Make more concise, Expand y Fix grammar, además de los botones Send now y Add to queue"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown mostrando un documento de notas de lanzamiento con una tabla, un diagrama de flujo de Mermaid y una lista de tareas, con las sugerencias iniciales del panel de IA a la izquierda"></td>
</tr>
<tr>
<td><b>Ask AI sobre una selección</b> — selecciona cualquier pasaje y aparece un chip de <b>Ask AI</b>: escribe una instrucción o elige una sugerencia, envíala al momento, o encola varias ediciones ancladas y ejecútalas de una sola vez. El mismo punto de entrada existe en todas las apps.</td>
<td><b>Se renderiza, se guarda como Markdown plano</b> — encabezados, listas, tablas, imágenes, bloques de código y diagramas de Mermaid en un editor de bloques Tiptap, que se escriben de nuevo como <code>.md</code> plano, con una exportación <b>Markdown → Word</b> totalmente local.</td>
</tr>
</table>

**Notas enlazadas, como las hace Obsidian.** Los `[[wiki links]]` llevan con
un clic a la nota que nombran, al escribir `[[` se ofrece autocompletado de
nombres de nota, y `![[…]]` incrusta una nota o una imagen en línea. Un panel
de **Backlinks** enumera todas las notas que apuntan a la abierta, y la vista
**Graph** traza el mapa de enlaces de toda la bóveda.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Búsqueda — encuentra el archivo que responde a la pregunta, con TypeSafe Jev

Todos los archivos de tu carpeta de trabajo se indexan en el dispositivo: los
nombres, las carpetas y el texto extraído de los archivos Word, Excel,
PowerPoint, PDF, Markdown y HTML, en un índice de texto completo SQLite con
tokenización adaptada a CJK. Activa **Jev search reranking** y los 20
primeros resultados locales son evaluados por
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
el modelo System One que devuelve una puntuación de relevancia calibrada por
documento en una sola llamada, en lugar de generar texto. La lista se
reordena según esa puntuación; si la llamada falla o agota el tiempo de
espera, se mantiene el orden local.

<img src="../assets/readme/search-jev-motion.webp" alt="Grabación de pantalla de la pantalla de inicio de GenOffice: al escribir laptop refresh policy aparecen primero una política de caché del navegador, un plan de renovación de marca y un calendario de actualización de paneles, mientras que el documento de estándares de equipamiento queda el último; la página de Ajustes muestra Jev search reranking activado en AI Media & Search con el endpoint de TypeSafe; la misma búsqueda muestra después el documento de estándares de equipamiento en primer lugar, con una insignia Jev junto al número de resultados" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Dos listas de resultados para la consulta laptop refresh policy, una junto a otra: sin Jev encabezan la lista el calendario de actualización de paneles, el plan de renovación de marca y la política de actualización de la caché del navegador, y el documento de estándares de equipamiento de la empresa es el quinto; con Jev, el documento de estándares de equipamiento, que establece el ciclo de sustitución de portátiles de tres años, es el primero"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="Ajustes de GenOffice, página AI Media & Search: el bloque Local file search con el interruptor Jev search reranking, la elección de endpoint entre OpenRouter y TypeSafe, y el campo de la clave de API"></td>
</tr>
<tr>
<td><b>Las mismas palabras, respuestas distintas</b> — «laptop refresh policy» coincide palabra por palabra con una política de actualización de la caché del navegador, un plan de renovación de marca y un calendario de actualización de paneles, así que la clasificación de texto completo los pone primero. Jev lee los extractos y sube al primer puesto el documento de estándares de equipamiento, el que establece el ciclo de sustitución de tres años. La insignia <b>Jev</b> junto al número de resultados indica cuándo el orden procede del modelo.</td>
<td><b>Desactivado por defecto, un interruptor para activarlo</b> — Ajustes → AI Media & Search → Local file search. Elige OpenRouter o TypeSafe directo, pega una clave y pulsa Test connection. Solo cuando el interruptor está activado salen del dispositivo extractos de los primeros resultados; el índice en sí nunca sale.</td>
</tr>
</table>

### 8 · Ask AI — tus archivos marcados con estrella, respondidos con fuentes

Marca con estrella los archivos con los que trabajas y el **Ask AI** de la
pantalla de inicio los trata como una base de conocimiento. Haz una pregunta
en lenguaje natural; el agente busca en los archivos marcados, lee los que
necesita y responde con una cita después de cada afirmación. Haz clic en una
cita y el archivo se abre en la app adecuada. Adjunta archivos a la pregunta
arrastrándolos, pegándolos o desde el menú **+** — las imágenes llegan al
modelo como entrada visual — y cada pregunta se guarda como su propia
conversación: cambia de una a otra, empieza una nueva, borra alguna; la lista
sobrevive a un reinicio.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Grabación de pantalla de Ask AI en GenOffice: en la pantalla de inicio se escribe la pregunta quick summary, what drove our Q3 growth and how did Asia-Pacific perform; el agente lee dos archivos marcados con estrella y responde con el lanzamiento de Aurora X1 y la expansión en Asia-Pacífico, cada afirmación seguida de un chip de cita que nombra el informe trimestral o el libro de ventas regionales; un clic en el chip del libro lo abre en Sheets con la fila de Asia-Pacífico resaltada" width="100%">

Ask AI busca en el mismo índice de texto completo local que la
[Búsqueda](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
y lee los archivos por páginas, así que el modelo solo ve los resultados y
los pasajes que pidió, a través del proveedor que elegiste. También puede
llamar a la CLI `genoffice` integrada para crear archivos directamente; cada
uno aparece como una tarjeta de artefacto bajo la respuesta, y un clic lo
abre.

### 9 · CLI — tu agente de programación maneja GenOffice, en tu equipo

GenOffice incluye una línea de comandos `genoffice` y un skill de agente.
Instala el skill y Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode o Windsurf podrán crear, convertir, leer y editar archivos Office
reales con los mismos motores que las apps, sin abrir una ventana.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides mostrando una presentación de ocho diapositivas sobre el Sistema Solar que un agente de programación construyó mediante la línea de comandos genoffice: la diapositiva de portada en el lienzo, ocho miniaturas a la izquierda y el panel de IA abierto" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Las ocho diapositivas renderizadas de la presentación del Sistema Solar, una junto a otra: portada, cronología de la exploración, cuatro cifras clave, gráfico de barras con el diámetro de los planetas, mundos rocosos frente a gigantes, la cifra destacada del 99,8 % del Sol, la cuadrícula de los cuatro gigantes y las conclusiones"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="Ajustes de GenOffice, página Integraciones: el skill genoffice instalado en Claude Code, con botones Instalar junto a Codex y Cursor"></td>
</tr>
<tr>
<td><b>Un solo prompt a tu agente</b> — «Crea una presentación de ocho diapositivas sobre el Sistema Solar». El agente lee el skill, escribe una hoja de estilos, un esquema y una especificación de página por diapositiva, genera las dos fotos con <code>genoffice image</code> y deja que <code>genoffice slides check</code> rechace todo lo que desborde o se superponga antes de que <code>genoffice create</code> ensamble el <code>.pptx</code> y <code>slides render</code> devuelva un PNG por diapositiva para revisarlo.</td>
<td><b>Instálalo una vez, desde Ajustes → Integraciones</b> — GenOffice muestra los agentes de programación que encuentra en este equipo y escribe el skill en cada uno de los que elijas. O descarga el skill como zip, o ejecuta <code>npx skills add genspark-ai/genoffice</code>. Los comandos y el flujo de trabajo completo están en <a href="#command-line-and-agent-skill">Línea de comandos y skill de agente</a>.</td>
</tr>
</table>

### 10 · MCP — las mismas herramientas a través del Model Context Protocol

Cada comando de `genoffice` es también una herramienta MCP. Claude Code,
Claude Desktop, Cursor y cualquier otro cliente MCP pueden iniciar
`genoffice mcp` por sí mismos, sin necesidad de instalar ningún skill ni
abrir una ventana, y obtienen 29 herramientas más las referencias de
operaciones como recursos. Un segundo servidor HTTP dentro de la app permite
que un agente construya un documento Word en una pestaña de editor visible
mientras lo observas.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Lapso de tiempo de Claude Code construyendo una presentación de inversión de ocho diapositivas sobre energías renovables mediante el servidor MCP de genoffice: busca figuras y fotos, comprueba cada imagen candidata con media, deck_start escribe la hoja de estilos y el esquema, deck_page añade una página comprobada cada vez, deck_build ensambla el .pptx y slides_render devuelve una imagen de cada diapositiva; la presentación terminada se abre después en GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides mostrando la presentación de ocho diapositivas Renewable Energy 2026 que Claude Code construyó mediante el servidor MCP de genoffice: la diapositiva de portada con una fotografía de un parque eólico en el lienzo y ocho miniaturas a la izquierda"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="Ajustes de GenOffice, página Integraciones, parte de MCP: el comando de una línea claude mcp add para Claude Code, el bloque JSON para Cursor, Claude Desktop y otros clientes MCP, y la opción de servidor HTTP local debajo"></td>
</tr>
<tr>
<td><b>Un prompt, 38 llamadas a herramientas, sin terminal</b> — «Crea una presentación de inversión de ocho diapositivas sobre energías renovables en 2026, con una foto real en la portada y dondequiera que una foto ayude». El agente obtiene las figuras y las fotos con <code>search</code>, pregunta a <code>media</code> si cada imagen candidata es una fotografía real, llama a <code>deck_start</code> con una hoja de estilos y un esquema, después <code>deck_page</code> una vez por diapositiva; cada página se comprueba contra el esquema y la paleta antes de conservarla, <code>deck_build</code> ensambla el <code>.pptx</code>, <code>slides_audit</code> busca desbordes, <code>slides_render</code> devuelve un PNG por diapositiva como contenido de imagen que el modelo puede mirar, y <code>deck_replace</code> corrige las tres páginas que no le convencieron.</td>
<td><b>Conéctate una vez, desde Ajustes → Integraciones</b> — copia la línea <code>claude mcp add</code> para Claude Code, o el bloque JSON en Cursor, Claude Desktop o cualquier otro cliente MCP. La opción B activa el servidor HTTP local para el editor de Word visible. Ambas se describen en <a href="#mcp-server">Servidor MCP</a>.</td>
</tr>
</table>

### 11 · Archivos antiguos — los `.doc`, `.xls` y `.ppt` de los años 2000 también se abren

Un `.doc` de Word 97–2003, un `.xls` de Excel o un `.ppt` de PowerPoint se abre como una copia convertida `.docx`, `.xlsx` o `.pptx` creada en tu equipo; el archivo original nunca se modifica. Se conservan imágenes, tablas, fórmulas, formatos de número, rellenos y diseño. Lo que cada formato conserva y lo que pierde está en [Los archivos antiguos y ODF se abren como copias convertidas](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Secuencia acelerada de GenOffice abriendo tres archivos de un informe anual ficticio de 2004: un .ppt de seis diapositivas que se recorre en Slides, un .doc con una imagen de portada y una tabla sombreada que se desplaza en Docs, y una tabla de ventas .xls con totales en Sheets; después, una diapositiva mostrada lado a lado, el .ppt original en PowerPoint junto a la presentación convertida en GenOffice" width="100%">

### 12 · Pizarra — de una frase a un diagrama, y la IA lo sigue editando

Describe un sistema, un proceso o un equipo y la IA lo dibuja en la pizarra como objetos que puedes mover y cambiar de estilo: diagramas de flujo, carriles, organigramas, mapas mentales, arquitecturas por capas y diagramas de secuencia. Vuelve a pedir y cambia colores, mueve, conecta o anota lo que ya está ahí. Los dibujos de Visio `.vsdx` se abren como objetos editables, se importan archivos de Mermaid, draw.io y Excalidraw, y la pizarra se exporta a PNG, SVG, PDF o Visio, o va directamente a una página de Docs o a una diapositiva de Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Time-lapse de la pizarra de GenOffice: una frase en el panel de IA se convierte en un diagrama de arquitectura de una tienda en línea de cuatro capas; una segunda petición pone en naranja la ruta de pagos y añade una nota adhesiva; después el panel de exportación inserta la pizarra en una presentación nueva de Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="Pizarra de GenOffice: el diagrama de arquitectura con la ruta de pagos en naranja y una nota adhesiva, junto al panel de IA con los cambios aplicados"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: una presentación nueva con la imagen del diagrama de la pizarra en la primera diapositiva"></td>
</tr>
<tr>
<td><b>Edita pidiéndolo</b> — «Pon en naranja todo lo que esté en la ruta de pagos y añade una nota adhesiva junto al diagrama». La respuesta enumera lo que va a cambiar (<i>Edit 4 · Add 1</i>) y nada se mueve hasta que lo aplicas.</td>
<td><b>De la pizarra a una presentación</b> — Export board → Insert into Slides coloca una imagen de la pizarra en una diapositiva. El mismo panel exporta PNG, SVG, PDF y Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Por qué GenOffice

- **Código abierto**, Apache-2.0, desarrollado abiertamente en GitHub.
- **Se ejecuta en tu equipo.** Apps nativas para macOS, Windows y Linux; los
  archivos se quedan en tu disco y cada edición, guardado y conversión ocurre
  en tu máquina.
- **Archivos Office reales.** `.docx`, `.xlsx` y `.pptx` nativos, con
  preservación de bytes: las partes del archivo que no tocas se copian
  exactamente igual.
- **Una IA que edita el propio documento.** Cambios con seguimiento en Docs,
  fórmulas y gráficos en vivo en Sheets, diapositivas dibujadas directamente
  en el lienzo, y cada turno de la IA deja una instantánea a la que puedes
  volver.
- **Tu modelo, tu clave.** Inicia sesión con Genspark, o usa tu propia clave
  para Claude, OpenAI, Gemini, DeepSeek y más; también incluye servidores
  locales y cualquier endpoint compatible con OpenAI.
- **PDF hecho como debe ser.** Edita el texto directamente en la página y
  convierte PDF a Word, Excel o PowerPoint en el dispositivo, con OCR del
  sistema para escaneos.
- **También Markdown y HTML**, con el mismo panel de IA y exportación local a
  Word.
- **Una búsqueda que encuentra la respuesta, no la palabra clave.** Búsqueda
  de texto completo en todos los documentos de tus carpetas, indexados en el
  dispositivo, con reordenación opcional por TypeSafe Jev, el modelo de
  juicio System One.
- **Ask AI sobre todos tus archivos.** Marca con estrella los archivos que
  importan y pregunta en lenguaje natural; cada respuesta cita el archivo del
  que procede, a un clic de distancia.
- **Skills.** Skills listos para usar o tu propio `SKILL.md`, adjuntos desde el menú **+** de cualquier panel de IA.
- **Automatizable.** Una línea de comandos `genoffice`, un skill de agente y
  un servidor MCP ponen todos los motores al servicio de Claude Code, Claude
  Desktop, Codex, Cursor y otros agentes, siempre en el dispositivo.
- **Gratis**, tanto para personas individuales como para equipos.

## Backends de IA

**Inicia sesión con Genspark** y no hay nada que configurar: las llamadas al
modelo se enrutan a través del proxy de Genspark (familias Claude, GPT y
Gemini) y los agentes obtienen búsqueda web y de imágenes, generación de
imágenes, y análisis de imagen/audio/video.

**O usa tu propia clave.** Settings → AI incluye Claude, OpenAI, Gemini,
DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow, PPIO, Command Code y
OpenCode Zen/Go, además de una ranura personalizada para cualquier endpoint
compatible con OpenAI (URL base + clave), incluidos servidores de modelos
locales. La búsqueda y los medios tienen sus propios proveedores por
capacidad en **AI Media & Search**: Serper, Serply, SearchApi, Tavily, Parallel,
Keenable, Exa o Firecrawl para búsqueda web, y
OpenAI, Gemini, Doubao/Seedream, GLM, Grok, Qwen, MiniMax, Stability, FLUX o cualquier
endpoint de imágenes compatible con OpenAI para generación de imágenes y
análisis de imagen/video, además de DeepSeek V4.1 Flash para análisis de
imagen.

**TypeSafe Jev** reordena la búsqueda de archivos de la pantalla de inicio.
En **AI Media & Search → Local file search**, activa Jev search reranking y
elige un endpoint: [OpenRouter](https://openrouter.ai/typesafe) (modelo
`typesafe/jev-1.13`) o la API propia de TypeSafe. La clave se guarda solo en
este dispositivo. Está desactivado por defecto; cuando está activado, los
extractos de los 20 primeros resultados locales se envían para su evaluación
y nada más sale de la máquina.

**Parallel** funciona sin cuenta: su Search MCP gratuito (con límite de
frecuencia) es la búsqueda web predeterminada siempre que no haya un inicio
de sesión de Genspark ni una clave de búsqueda configurados, y se ejecuta
antes que el scraping de DuckDuckGo. Selecciona Parallel en Web search e
introduce una clave de [Parallel](https://platform.parallel.ai/) para usar
en su lugar la Search API. Keenable tampoco necesita clave; una clave solo
eleva los límites de frecuencia.

Toda la suite incluye temas claro, oscuro y del sistema. Los temas solo
cambian lo que se ve en pantalla: las exportaciones, las impresiones y los
archivos guardados siempre conservan los colores propios del documento.

## <a id="skills"></a>Skills

Un skill es un `SKILL.md` que le dice a la IA cómo hacer bien una tarea: un informe semanal, un NDA, un plan de clase.
GenOffice incluye un conjunto y acepta los tuyos, en el mismo formato que usan los agentes de código.

- **Ajustes → Skills.** **Instala** un skill recomendado o **Importa** una carpeta, un zip o un único `SKILL.md`. Al importar no se ejecuta nada. La pestaña **Todas** muestra todo el catálogo recomendado en un solo lugar, con descripciones en el idioma de la aplicación.
- **En un chat.** Abre el menú **+** junto al cuadro de texto de cualquier panel de IA, elige **Skills**, marca uno y envía. El skill solo acompaña a ese mensaje.

---

## <a id="command-line-and-agent-skill"></a>Línea de comandos y skill de agente

Todo lo que las apps pueden hacer con un archivo, la línea de comandos
`genoffice` puede hacerlo desde una terminal: inspeccionar, convertir, crear,
leer y editar Word, Excel, PowerPoint, PDF, Markdown y HTML con los mismos
motores, sin interfaz gráfica. Se instala con GenOffice, no necesita ningún
runtime propio y nunca envía un documento a ninguna parte. Junto con el
**skill de agente** incluido, convierte a un agente de programación en un
trabajador documental que produce archivos Office reales en lugar de
aproximaciones en Markdown.

**Funciona con:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode y Windsurf de forma nativa, con cualquier otro agente que lea
skills, y, a través del [servidor MCP](#mcp-server), Claude Desktop y
cualquier cliente MCP.

### Instalar el skill

| Cómo                                      | Qué ocurre                                                                                                                                                                                              |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Ajustes → Integraciones** en la app     | Muestra los agentes encontrados en este equipo; con un clic escribe el skill en cada uno de los que elijas. Aparece un botón **Actualizar** cuando una versión de GenOffice trae un skill más reciente. |
| **Descargar como zip** en la misma página | El formato que claude.ai, las apps de escritorio de Claude y otros asistentes aceptan como skill subido.                                                                                                |
| `npx skills add genspark-ai/genoffice`    | Lo instala desde este repositorio en cualquier agente compatible con skills.                                                                                                                            |

Después abre un chat nuevo y pide un documento. El skill enseña al agente
cuándo recurrir a `genoffice`, cómo leer un archivo antes de editarlo y cómo
comprobar su propio trabajo.

### Inicio rápido desde la terminal

```bash
genoffice --version
genoffice info report.docx --json                  # headings and blocks; or sheets, slides, pages
genoffice convert report.md --to pdf               # md/html/docx/xlsx/pptx → pdf, pdf → docx/xlsx/pptx/md/html, odt/ods/odp → docx/xlsx/pptx, doc/dot → docx, ppt → pptx, …
genoffice create --type docx --from notes.md --out notes.docx
genoffice create --type xlsx --from table.json --out sales.xlsx   # "=SUM(B2:B9)" cells stay live formulas
genoffice docs read report.docx --range 0-9 --json # then `docs apply --ops edits.json` edits in place
genoffice docs compare original.docx revised.docx --out redline.docx   # the differences as tracked Word revisions
genoffice render report.docx --out shots/          # one PNG per page, to look at what you made
genoffice open sales.xlsx                          # hand the result to the editor
```

Cada comando imprime un resumen de una línea, o un único objeto JSON con
`--json`. Las ediciones son atómicas: una operación rechazada deja el archivo
intacto y devuelve un error con indicaciones. `genoffice help` muestra la
lista actual de comandos; la referencia completa está en
[packages/cli/README.md](../../packages/cli/README.md).

### Lo que el agente ejecuta realmente

La presentación del Sistema Solar de la [demo](#demo) llevó un solo prompt
en Claude Code. Por detrás, el agente siguió el flujo de trabajo por etapas
del skill y la CLI comprobó cada etapa antes de iniciar la siguiente:

```bash
genoffice capabilities --json                        # which cloud tools GenOffice has configured
genoffice guide slides design                        # the deck workflow and layout library
genoffice image "the eight planets in a row …" --aspect 16:9 --out deck/assets/cover.jpg
genoffice slides check deck/outline.json --json      # 8 pages, no findings
genoffice slides check deck/pages/01.json --json     # builds one slide, audits overflow and overlap
…                                                    # one page file per slide, fixed until each check is clean
genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/solar-system.pptx --json
genoffice slides render deck/solar-system.pptx --out deck/shots --json
genoffice slides audit deck/solar-system.pptx --json    # 8 slides, no layout issues
genoffice slides replace deck/solar-system.pptx --slide 4 --spec deck/pages/05.json --json
genoffice open deck/solar-system.pptx
```

Dentro de `genoffice` no se hace ninguna llamada a un modelo: el agente
piensa, la CLI construye y comprueba, y el resultado se abre en GenOffice o
en PowerPoint como un `.pptx` normal.

### <a id="mcp-server"></a>Servidor MCP

Los mismos comandos están disponibles como herramientas de
[Model Context Protocol](https://modelcontextprotocol.io) para asistentes
que no pueden ejecutar una terminal o a los que prefieras no dársela. Hay
dos formas de conectarse, ambas con fragmentos listos para copiar en
**Ajustes → Integraciones → MCP**:

| Vía                                   | Qué es                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| ------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`** (recomendado) | Un servidor stdio que el propio asistente inicia; GenOffice no necesita estar abierto. Una herramienta por comando (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) más el flujo de presentación por etapas `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Las operaciones, especificaciones y el Markdown se pasan en línea, así que un cliente sin sistema de archivos también funciona. |
| **B · Servidor HTTP local**           | Se ejecuta dentro de la app GenOffice en `http://127.0.0.1:3093/mcp` (Streamable HTTP, con SSE heredado). Sus herramientas manejan una pestaña de editor de Word visible: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, y ves cómo el documento va tomando forma. Desactivado por defecto; actívalo en el mismo panel de ajustes.                                                                                                                                                                        |
| **C · `genoffice mcp --http`**        | El conjunto de herramientas stdio como servidor Streamable HTTP para clientes en otras máquinas: un contenedor, un sandbox, un equipo compartido de tu red. Los archivos viajan con las llamadas: `PUT /files/<name>` sube uno y devuelve una URL, cada parámetro `file` acepta una URL http(s), y una herramienta que escribe un archivo lo devuelve como URL de descarga y, cuando es pequeño, también los bytes como recurso MCP. `--host 0.0.0.0` lo abre a la red, `--token` lo protege.                                                                  |

```bash
# Claude Code
claude mcp add --transport stdio genoffice -- genoffice mcp
```

```jsonc
// Cursor, Claude Desktop or any other MCP client
{ "mcpServers": { "genoffice": { "command": "genoffice", "args": ["mcp"] } } }
```

```bash
# On the machine that has GenOffice (private network; add --token for a shared box)
genoffice mcp --http 3093 --host 0.0.0.0 --token "$GENOFFICE_MCP_TOKEN"

# From the client: upload, then use the URL wherever a tool takes a file
curl -T report.docx -H "Authorization: Bearer $GENOFFICE_MCP_TOKEN" http://server:3093/files/
#   → { "url": "http://server:3093/files/<id>/report.docx", ... }
#   docs_read({ "file": "http://server:3093/files/<id>/report.docx" })
#   docs_apply(...) → output_url, downloadable with curl -o
```

Por HTTP, cada sesión recibe una carpeta temporal privada, las rutas
relativas y las carpetas de presentación se resuelven dentro de ella, `open`
no se ofrece y, con `GENOFFICE_ALLOWED_ROOTS` sin definir, las herramientas
no pueden salir del almacén de archivos del propio servidor. `render`,
`convert` a PDF y `create_pdf` siguen iniciando un proceso oculto de
GenOffice, así que un host sin interfaz gráfica necesita la app instalada y
una pantalla virtual (`xvfb-run`).

Aquí `genoffice` es la CLI incluida dentro de la app (en macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; el panel de
ajustes imprime la ruta exacta de tu instalación). El servidor lleva sus
propias instrucciones de flujo de trabajo y expone las referencias de
operaciones como recursos `genoffice://guide/*`, así que no hace falta
ningún skill; el skill y el servidor MCP pueden coexistir y el asistente
elige uno. Las funciones en la nube (`search`, `image`, `media`) siguen
pasando por el proveedor configurado en GenOffice; todo lo demás se ejecuta
localmente, y `GENOFFICE_ALLOWED_ROOTS` limita cada herramienta a las
carpetas que indiques.

La presentación sobre energías renovables de la [demo](#demo) es lo que
parece, desde el lado del protocolo, un solo prompt en Claude Code con solo
el servidor MCP de `genoffice` conectado:

```text
capabilities · guide(slides, spec) · guide(slides, design)
search(query) ×4                         → IEA, BNEF and IRENA figures for the slides
search(query, images) ×7 · media(url, ask) ×7
                                         → candidate photos, each one checked to be a real photograph
deck_start(dir, style, outline)          → outline checked: 8 pages to write
deck_page(dir, 0, page) … deck_page(dir, 7, page)
                                         → each page checked against the outline and the palette; one page sent again
deck_build(dir, out)                     → renewables-2026.pptx, no image failures
slides_audit(file) · slides_render(file, out)
                                         → no layout findings; 8 PNGs come back as image content
deck_replace(dir, n, page) ×3 · slides_render(file, out)
                                         → three pages fixed after looking at the renders
```

Treinta y ocho llamadas, unos trece minutos, y el asistente nunca tocó una
terminal: las figuras, las fotos, las guías, las comprobaciones y las
renderizaciones viajaron todas como resultados de herramientas MCP. Solo
`search` y `media` salieron de la máquina, hacia el proveedor configurado
en GenOffice.

## <a id="download"></a>Descargar

| Plataforma                              | Requisitos                                            | Descarga                                                                                         |
| --------------------------------------- | ----------------------------------------------------- | ------------------------------------------------------------------------------------------------ |
| **macOS** — Apple Silicon (arm64)       | macOS 11+                                             | [Última versión `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)        |
| **macOS** — Intel (x64)                 | macOS 11+                                             | [Última versión `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)          |
| **Windows** (x64, la mayoría de los PC) | Windows 10+, Intel/AMD                                | [Instalador `-x64.exe` más reciente](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** en Arm (ARM64)              | Windows 11 en Arm (Snapdragon X y similares)          | [Instalador `-arm64.exe` más reciente](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu             | x86_64, glibc 2.34+ (Ubuntu 22.04 o posterior)        | [Última versión `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                |
| **Linux** — Fedora / RHEL / openSUSE    | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [Última versión `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                |
| **Linux** — otras distribuciones        | x86_64, glibc 2.34+, FUSE 2                           | [Última versión `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)           |

Todas las compilaciones provienen de `main`; los instaladores de macOS y
Windows están firmados. Las versiones anteriores están en la página de
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Instalación en Linux</b></summary>

El paquete deb se instala con apt: descarga las dependencias y añade
GenOffice al menú de aplicaciones:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

En Fedora, la familia RHEL u openSUSE, instala el rpm en su lugar:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

El deb y el rpm también añaden plantillas en blanco para Dolphin, de KDE
Plasma: clic derecho en una carpeta → **Create New** muestra _GenOffice
Document_, _GenOffice Spreadsheet_ y _GenOffice Presentation_. Se guardan en
`/usr/share/templates` y se eliminan junto con el paquete.

El AppImage se ejecuta directamente: instala el runtime de FUSE 2
(`sudo apt install libfuse2`; en Ubuntu 24.04 el paquete es `libfuse2t64`),
haz que el archivo sea ejecutable y luego ejecútalo:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

En un Chromebook, los mismos paquetes funcionan dentro del entorno Linux (Crostini): los detalles están en [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Cómo funciona

Siete apps de Electron — Docs, Sheets, Slides, PDF, Markdown, HTML y el
shell con pestañas — comparten una única capa de motor formada por paquetes
puros de TypeScript, más un sidecar en Rust para `.xlsx`. El archivo original
siempre es la fuente de verdad: los cambios se aplican como parches
acotados, y todo lo que el editor no tocó sobrevive intacto el ida y vuelta.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

El recorrido paquete por paquete (motores docx/pptx, `pdf2docx`,
`html2docx`, el núcleo del agente y los proveedores) está en
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Los archivos antiguos y ODF se abren como copias convertidas

Los formatos que GenOffice no puede volver a escribir — los antiguos
`.doc`/`.dot` de Word, `.hwp`/`.hwpx` de Hancom, `.xls` de Excel 97, `.tsv`,
el antiguo `.ppt` de PowerPoint y la familia OpenDocument (`.odt`, `.ott`,
`.ods`, `.ots`, `.odp`, `.otp`) — son importaciones, no archivos nativos.
Al abrir uno, se convierte en tu equipo en una copia `.docx`, `.xlsx` o
`.pptx` y se abre esa copia; el original no se vuelve a leer ni se escribe
nunca.

- Docs y Slides preguntan primero dónde poner la copia (por defecto, el
  `.docx`/`.pptx` hermano junto al original), de modo que cada guardado
  posterior va a parar ahí. Un `.ppt` se convierte con sus patrones, la
  geometría de las formas, los rellenos, las imágenes y el formato del texto,
  así que la presentación se ve como la mostraba PowerPoint; las notas, las
  animaciones, las transiciones y los hipervínculos todavía no se conservan.
- Sheets abre el libro convertido de inmediato y dirige el primer guardado a
  través de Guardar como hacia un `.xlsx` nuevo. `.csv` es la excepción:
  conserva su identidad y al guardar se escriben los valores de vuelta en el
  `.csv`, como hace Excel.
- La conversión es de un solo sentido y puede descartar funciones que el
  formato de origen tiene pero OOXML no. `.doc`, `.ppt`, `.hwp` y los
  formatos ODF muestran un cuadro de confirmación que lo advierte; marca
  «Convert without asking next time» para omitirlo, y «Ask before converting
  legacy files» en Settings → General lo vuelve a activar.

## Desarrollo

```bash
npm install
npm run fixtures     # generate test .docx fixtures
npm test             # engine + app unit tests (docs/sheets/slides need no display)
npm run typecheck    # tsc --noEmit across every workspace
npm run dev          # all six editors + shell against Vite dev servers
npm run dev:docs     # a single app (same pattern works per workspace)
npm run dist:mac     # package macOS dmg (regenerates third-party notices)
npm run dist:win     # package Windows nsis installer
npm run dist:linux   # package Linux AppImage + deb + rpm
```

La app de sheets además necesita un toolchain de Rust para su sidecar de
xlsx (`cargo` en el PATH); `npm run build -w @genoffice/sheets` lo compila
automáticamente. Consulta [CONTRIBUTING.md](../../CONTRIBUTING.md) para ver
las comprobaciones que debe pasar cada cambio y cómo se integran las pull
requests.

## Comunidad

GenOffice está en desarrollo activo y tu opinión ayuda a darle forma.

- **Reporta un error o solicita una función** en
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Únete al chat de grupo de GenOffice** en
  [GenTeam](https://genoffice.ai/join) para hablar con el equipo y otros
  usuarios.
- **Sigue a [@merrickbuilds](https://x.com/merrickbuilds) en X** para ver
  notas de versión, demos y lo próximo que se está construyendo.
- **Dale una estrella al repositorio** si GenOffice te resulta útil: es la
  mejor forma de apoyar el proyecto.

## Preguntas frecuentes

<details>
<summary><b>¿Es GenOffice gratuito?</b></summary>

Sí. GenOffice es gratuito y de código abierto bajo la licencia Apache-2.0:
sin prueba gratuita, sin nivel de pago para las apps en sí.

</details>

<details>
<summary><b>¿Puede GenOffice abrir archivos de Microsoft Word, Excel y PowerPoint?</b></summary>

Sí. GenOffice abre y guarda archivos nativos `.docx`, `.xlsx` y `.pptx`. Al
guardar se preservan los bytes: las partes del archivo que no tocaste se
escriben de nuevo byte por byte, así que los documentos siguen funcionando
en Microsoft Office. Los archivos antiguos `.doc`/`.dot`, `.xls` y `.ppt`
también se abren, como copias convertidas `.docx`/`.xlsx`/`.pptx` — consulta
[Los archivos antiguos y ODF se abren como copias
convertidas](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>¿Funciona GenOffice sin conexión?</b></summary>

La edición de documentos es completamente local: los archivos nunca salen
de tu equipo para abrirse, editarse, guardarse o convertirse. Las funciones
de IA (agentes, búsqueda, herramientas de imagen) necesitan conexión a la
red, ya sea con un inicio de sesión de Genspark o con tu propia clave de API
de modelo.

</details>

<details>
<summary><b>¿Puede GenOffice editar archivos PDF?</b></summary>

Sí: una edición real de texto e imágenes en PDF que reescribe el flujo de
contenido de la página conservando las fuentes originales, sin recurrir a
anotaciones que tapan el contenido.

</details>

<details>
<summary><b>¿Puede GenOffice convertir PDF a Word, Excel o PowerPoint?</b></summary>

Sí, íntegramente en el dispositivo: extracción a nivel de carácter con
PDFium más análisis de diseño basado en geometría, sin servicios en la nube
ni subidas. Las páginas escaneadas también quedan cubiertas: en macOS y
Windows el OCR del sistema las lee, así que se convierten en texto editable
en lugar de una imagen de página.

</details>

<details>
<summary><b>¿Puedo usar mi propio modelo de IA o clave de API?</b></summary>

Sí. Además del inicio de sesión sin clave con Genspark, GenOffice admite tu
propia clave para Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao,
MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference,
Atlas Cloud y OpenCode Zen/Go, además de cualquier endpoint compatible con OpenAI, incluidos servidores de modelos locales. La
búsqueda, la generación de imágenes y el análisis de imagen/video usan sus
propias claves en Settings → AI Media & Search.

</details>

<details>
<summary><b>¿Puedo desactivar el panel de IA?</b></summary>

Sí. Settings → AI incluye un interruptor **Show the AI sidebar**. Al
desactivarlo, cada editor oculta la barra lateral y los documentos nuevos
dejan de abrirla por su cuenta. Una acción de IA explícita — un botón de la
cinta de opciones, un elemento del menú — sigue abriendo el panel para ese
documento, y al cerrarlo vuelve a quedar oculto.

</details>

<details>
<summary><b>¿Puede GenOffice convertir HTML a Word?</b></summary>

Sí: Export as Word en la app de HTML produce un `.docx` nativo y editable,
íntegramente en el dispositivo. La página se renderiza en el Chromium
integrado y se reduce a estructuras reales de Word: encabezados, párrafos,
listas, tablas, tarjetas, filas de KPI, campos de formulario y fondos de
página; solo los elementos visuales sin equivalente en Word (gráficos,
iconos, cajas decoradas) se incrustan como imágenes.

</details>

<details>
<summary><b>¿Puedo manejar GenOffice desde Claude Code, Codex, Cursor o un script?</b></summary>

Sí. GenOffice instala una línea de comandos `genoffice` que ejecuta los mismos
motores sin interfaz gráfica: inspecciona, convierte, crea, lee y edita
documentos desde una terminal o un script, con salida `--json` para
programas. El skill de agente incluido enseña a Claude Code, Codex, Cursor,
Gemini CLI, GitHub Copilot, OpenCode y Windsurf a usarla; instálalo desde
**Ajustes → Integraciones**. Consulta
[Línea de comandos y skill de agente](#command-line-and-agent-skill).

</details>

<details>
<summary><b>¿GenOffice recopila algún dato?</b></summary>

Las compilaciones oficiales empaquetadas envían por defecto un análisis de
uso limitado, y puedes desactivar este reporte en cualquier momento en
Settings → General. El análisis nunca envía el contenido de los documentos,
nombres de archivo, rutas de archivo, identidad de la cuenta ni direcciones
de correo electrónico. Consulta [GenOffice Privacy](../../PRIVACY.md) para
ver la lista completa de eventos y datos.

</details>

## Seguridad

Consulta [SECURITY.md](../../SECURITY.md) para conocer la postura de
seguridad del proceso (sandboxing del renderer, validación de IPC, control
de enlaces externos) y los modelos de amenaza para el contenido generado por
IA.

## Agradecimientos

GenOffice no sería posible sin estos proyectos de código abierto:

- [Electron](https://www.electronjs.org/): el runtime de escritorio de
  todas las apps.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0): el núcleo de
  interfaz de hoja de cálculo que Sheets extiende.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, incluido
  mediante [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)):
  el motor de flujo de contenido detrás de la edición real de texto e
  imágenes en PDF.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) y
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT): renderizado de PDF y
  ensamblaje de documentos.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/):
  los editores de bloques de Docs y Markdown.
- [CodeMirror](https://codemirror.net/) (MIT): el editor de código fuente en
  HTML.
- [Konva](https://konvajs.org/): renderizado en canvas para Slides y los
  gráficos de Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm): métricas de
  composición de texto (text-shaping) para escrituras complejas.
- [calamine](https://github.com/tafia/calamine) e
  [IronCalc](https://github.com/ironcalc/IronCalc): las capas de lectura y
  cálculo del sidecar de xlsx en Rust.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0): el decodificador
  MicroType Express para las fuentes de PowerPoint incrustadas, portado a
  TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT): lee documentos `.hwp`
  binarios y los convierte a HWPX para la importación de Hancom; su
  compilación WebAssembly incluye los crates de Rust y el port de
  hwp-extract de Volexity que figuran en los avisos de terceros. "한글",
  "한컴", "HWP" y "HWPX" son marcas registradas de Hancom Inc.; GenOffice no
  está afiliado a Hancom.
- [React](https://react.dev/) (MIT): la capa de interfaz de usuario de cada
  app.
- [Mermaid](https://mermaid.js.org/) (MIT) y [KaTeX](https://katex.org/)
  (MIT): diagramas y matemáticas en Markdown y Docs.
- [opentype.js](https://opentype.js.org/) (MIT): análisis de fuentes para
  métricas y búsqueda de glifos.
- [JSZip](https://stuk.github.io/jszip/) (MIT) y
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT): las capas de contenedor OOXML y XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT): el conjunto de iconos de las cintas de opciones.
- [electron-updater](https://www.electron.build/) (MIT): las actualizaciones
  dentro de la app.
- Las fuentes Liberation, Carlito, Caladea y Noto CJK (OFL/Apache-2.0): las
  fuentes de documento incluidas.

`npm run notices` regenera el resumen de licencias de terceros incluido
(`tools/gen-third-party-notices.mjs`); todas las dependencias en tiempo de
ejecución son MIT/Apache-2.0/BSD-3-Clause/OFL.

## Licencia

GenOffice tiene licencia [Apache License 2.0](../../LICENSE), con una
excepción: el directorio `ee/` está reservado para futuros módulos
empresariales y está cubierto por la
[GenOffice Enterprise License](../../ee/LICENSE).

Los nombres y logotipos de GenOffice y Genspark son marcas registradas de
Mainfunc, Inc. La licencia Apache-2.0 no otorga permiso para usarlos
(consulta la sección 6); los forks deben usar su propia identidad de marca.
