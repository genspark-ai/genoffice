<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — la suite bureautique IA open source : Docs, Sheets, Slides, PDF, Markdown et HTML avec un panneau IA intégré" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>La première suite bureautique IA open source complète au monde.</b><br>
Fichiers Word, Excel, PowerPoint et PDF, modifiés par vous et votre IA, enregistrés dans les formats natifs.</p>

<p align="center"><b>Nouveau :</b> <a href="#voice-control"><b>la commande vocale — comme OpenAI Skydive, mais open source</b></a>.<br>
Dites une commande et elle modifie le vrai fichier, sur Mac, Windows et Linux. Désactivée par défaut.</p>

<p align="center"><b>Nouveau :</b> <a href="#narrated-video"><b>des diapositives qui se présentent toutes seules — vidéo narrée et court-métrage</b></a>.<br>
Un deck devient une vidéo qui guide le spectateur de bout en bout, avec une voix prédéfinie ou la vôtre. Chaque phrase reste modifiable.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="License: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Latest release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub stars"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Follow @merrickbuilds on X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <b>Français</b> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Télécharger</b></a> ·
  <a href="#voice-control"><b>Commande vocale</b></a> ·
  <a href="#narrated-video"><b>Vidéo narrée</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Site web</b></a> ·
  <a href="https://genoffice.ai/join"><b>Communauté</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Confidentialité</b></a>
</p>

GenOffice est une alternative gratuite et open source à Microsoft Office pour
macOS, Windows et Linux. Elle ouvre et enregistre des fichiers natifs
`.docx`, `.xlsx` et `.pptx`, permet d'éditer des PDF, du Markdown et du HTML,
et place un agent IA au cœur de chaque document — pas une simple fenêtre de
chat greffée sur le côté, mais un éditeur qui lit le fichier, effectue la
modification, et vous montre exactement ce qu'il a touché. Les fichiers ODF
(`.odt`, `.ods`, `.odp` et les modèles `.ott`/`.ots`/`.otp`) s'ouvrent sous
forme de copies OOXML modifiables, tout comme les anciens fichiers Word
`.doc`/`.dot`, Excel 97 `.xls` et PowerPoint 97–2003 `.ppt` ainsi que les
documents Hancom (`.hwp`, `.hwpx`) ; ces importations se limitent à
l'ouverture — l'enregistrement écrit de l'OOXML, jamais le format source.

- **Formats natifs, préservation au bit près.** Seul ce que vous modifiez est
  réécrit. Le reste du fichier est conservé à l'identique, si bien que vos
  documents continuent de fonctionner dans Word, Excel et PowerPoint.
- **Une IA que vous pouvez vérifier.** Les modifications arrivent sous forme
  de suivi des modifications et de diffs, avec une annulation en un clic. Les
  feuilles de calcul reçoivent de vraies formules, pas des chiffres collés.
  Les diapositives et les pages sont générées directement sur le canevas et
  restent entièrement modifiables. Masquez au modèle une sélection de Docs ou
  une plage de cellules de Sheets et l'IA ne voit qu'un espace réservé nommé ;
  les mots d'origine restent dans le fichier et reviennent. Ce masquage couvre
  l'IA de l'application — la CLI, les outils MCP et l'export sans interface
  graphique lisent directement le fichier et voient toujours ces mots.
- **Local par conception.** L'ouverture, l'édition, l'enregistrement et la
  conversion des fichiers se font sur votre machine. Les conversions
  PDF → Word / Excel / PowerPoint, Markdown → Word et HTML → Word s'exécutent
  toutes en local. Seuls les appels à l'IA quittent la machine, vers le
  fournisseur de votre choix.
- **Retrouvez les fichiers par ce qu'ils disent.** L'écran d'accueil cherche
  dans les noms, les dossiers et le texte intégral de vos fichiers `.docx`,
  `.xlsx`, `.pptx`, PDF, Markdown et HTML à partir d'un index SQLite local,
  CJK compris. En option, les premiers résultats sont reclassés par
  **[TypeSafe Jev](https://typesafe.ai/)**, le modèle de jugement System One,
  afin que le fichier qui répond à votre question arrive en tête.
- **Interrogez vos fichiers, sources à l'appui.** Marquez d'une étoile un
  ensemble de documents et **Ask AI**, sur l'écran d'accueil, répond aux
  questions qui les concernent en citant le fichier derrière chaque
  affirmation, pour que vous puissiez l'ouvrir et vérifier.
- **Vos clés ou aucune.** Connectez-vous avec Genspark pour vous dispenser de
  clé, ou utilisez votre propre clé pour Claude, OpenAI, Gemini, DeepSeek,
  Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty,
  Opper, Cheaper Inference, Atlas Cloud, ou tout point de terminaison
  compatible OpenAI, y compris les serveurs locaux.
- **Parlez-lui.** Une commande vocale, dans l'esprit d'OpenAI
  Skydive et open source : dites "make a three-slide deck from this" ou
  "undo that" et GenOffice modifie le fichier ouvert. Désactivée par défaut —
  voir [Commande vocale](#voice-control).
- **Envoyez l'exposé, pas seulement les diapositives.** Slides écrit un script
  pour chaque diapositive, le met en voix et exporte une vidéo avec des
  sous-titres et un pointeur sur ce dont on parle — ou recompose le deck en
  court-métrage. Voir [Des diapositives qui se présentent toutes
  seules](#narrated-video).
- **Scriptable et prêt pour les agents.** L'application embarque une ligne de
  commande `genoffice` et un skill pour Claude Code, Codex, Cursor, Gemini
  CLI, GitHub Copilot, OpenCode et Windsurf, si bien qu'un agent de codage
  peut créer, convertir, lire et modifier de vrais fichiers Office sur votre
  machine sans ouvrir de fenêtre.

**À télécharger :** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon et Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 et Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
détails et prérequis dans la section [Télécharger](#download).

## <a id="voice-control"></a>Commande vocale — comme OpenAI Skydive, mais open source

**Dites-le, et GenOffice le fait — dans le vrai fichier.** Skydive a montré ce
que cela peut donner de parler à son ordinateur. GenOffice apporte la même idée
à une suite bureautique dont vous pouvez lire le code source : dites une
commande et elle modifie le document ouvert, en crée un nouveau à partir de
celui-ci et annule la dernière étape quand vous dites "undo that".

<img src="../assets/readme/voice-control-motion.webp" alt="La vidéo de la commande vocale de GenOffice lue en boucle muette : la commande vocale est activée dans les Réglages, une commande dictée colore en rouge les cellules de septembre supérieures à 100 000 et une autre l'annule, une présentation est créée à partir du classeur et son titre est agrandi et passé en bleu, un organigramme est dessiné sur un tableau blanc, et la page d'accueil d'un café est créée, renommée et recolorée" width="100%">

Tout ce que montre la vidéo est un enregistrement de l'application exécutant
la commande du sous-titre ; les temps d'attente sont accélérés et les commandes
ont été envoyées à la fenêtre vocale par un script.

- **"Give every September figure above one hundred thousand a red background."**
  Une mise en forme conditionnelle arrive sur la feuille. **"Undo that."** — elle disparaît.
- **"Make a three-slide deck from this."** Le classeur est confié à Slides et
  revient sous la forme d'un `.pptx` modifiable. **"Make the title bigger and turn it blue."**
  Le titre change sur la diapositive, sous vos yeux.
- **"Open a whiteboard and draw our order approval flow."** Un nouveau tableau
  blanc, avec le diagramme à couloirs dessus.
- **"Make a landing page for a small neighborhood coffee shop."** Une page est
  rédigée, puis **"Change the shop name to Blue Door Coffee."** et
  **"Make the buttons green."** continuent de la modifier.

|                    | Commande vocale de GenOffice                                                        | OpenAI Skydive                  |
| ------------------ | ----------------------------------------------------------------------------------- | ------------------------------- |
| Fonctionne sur     | macOS, Windows, Linux                                                               | macOS (Windows en préparation)  |
| Code source        | Ouvert, Apache-2.0                                                                  | Fermé                           |
| Accès              | Application gratuite ; connectez-vous avec Genspark ou utilisez vos propres modèles | ChatGPT Pro et Business Premium |
| Sur quoi elle agit | Le document ouvert dans GenOffice, et d'autres applications sur macOS et Windows    | Les applications de votre Mac   |

**Désactivée par défaut.** Activez-la dans
**Settings › Voice** ; un bouton de
microphone apparaît dans la barre d'onglets. Parlez, ou tapez la même commande
dans la fenêtre vocale. Lorsque vous êtes connecté à Genspark, votre voix et la
commande sont envoyées à Genspark pour être reconnues et exécutées ; sinon,
renseignez vos propres modèles dans
**Settings › Voice › Voice control models**. C'est le modèle qui décide
comment exécuter chaque commande, donc la même phrase ne suit pas toujours le
même chemin — dites "undo that" quand une étape n'est pas ce que vous vouliez.
Piloter d'autres applications nécessite les autorisations d'accessibilité et
d'enregistrement de l'écran du système, et n'est disponible que sur macOS et
Windows.

## <a id="narrated-video"></a>Des diapositives qui se présentent toutes seules — vidéo narrée et court-métrage

**Un deck que vous envoyez arrive sans vous. Désormais, il peut emporter
l'exposé avec lui.** Slides écrit ce qu'un présentateur dirait sur chaque
diapositive, le met en voix phrase par phrase et exporte un `.mp4` dans lequel
le deck est présenté : des sous-titres sous la diapositive, et un pointeur sur
le graphique, le chiffre ou la ligne dont parle chaque phrase. Envoyez-le à un
client avant l'appel, au collègue qui a manqué la réunion, ou publiez-le —
personne n'a à s'installer pour enregistrer quoi que ce soit.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Une boucle muette de GenOffice Slides réalisant une vidéo narrée d'un deck de lancement de huit diapositives pour une machine à expresso fictive appelée Brio One : une voix prédéfinie, le pointeur curseur et une musique douce sont choisis dans les réglages de narration, une phrase du script d'une diapositive est retapée et seule cette phrase est remise en voix, la vidéo est exportée, la vidéo terminée montre un curseur qui se déplace vers ce dont parle chaque phrase, avec la phrase en sous-titre, et un court-métrage tiré du même deck fait défiler ses chiffres clés" width="100%">

Tout ce que montre la boucle est un enregistrement de l'application ; les temps
d'attente sont accélérés, et la boucle n'a pas de son.

- **Un script, pas une boîte noire.** Le script de chaque diapositive se trouve
  à côté d'elle, dans le volet Script. Retapez une phrase, ajoutez-en une,
  pointez-la vers un autre élément, ou demandez à l'IA de réécrire une
  diapositive — seules les phrases qui ont changé sont remises en voix.
- **Une voix prédéfinie, ou la vôtre.** Choisissez l'une des voix prédéfinies,
  proposées dans plusieurs langues, ou la voix que vous avez enregistrée dans
  **Settings › Voice**. Choisissez la vitesse, la façon dont la vidéo pointe —
  un curseur, un cadre de surbrillance ou un projecteur —, l'affichage ou non
  des sous-titres, et la musique de fond.
- **Deux types de vidéo à partir d'un seul deck.** La **vidéo narrée** parcourt
  les diapositives comme vous les présenteriez, pour quand c'est le contenu qui
  compte. Le **court-métrage** recompose tout le deck en 20 à 40 secondes
  d'animation avec une bande-son, pour quand le deck doit d'abord capter
  l'attention.
- **Cela reste un deck.** Le script et la narration sont enregistrés dans le
  `.pptx`, si bien que le fichier s'ouvre, se modifie et se présente toujours
  comme des diapositives.

Les deux se trouvent dans l'onglet **Video** de Slides : **Create Narrated
Video**, puis **Export Video** ; ou **Generate short film**. Les voix
nécessitent une connexion à Genspark, et le court-métrage est écrit par le
modèle défini dans le panneau IA. Depuis un terminal ou un agent,
`genoffice slides narrate deck.pptx` met un deck en voix de la même façon —
voir [Ligne de commande et skill d'agent](#command-line-and-agent-skill).

## <a id="demo"></a>Démonstration

Sept applications, un seul panneau IA, une recherche de fichiers reclassée
par TypeSafe Jev, un Ask AI qui répond à partir de vos fichiers marqués
d'une étoile en citant ses sources, et une ligne de commande pour votre
agent de codage. Chaque capture d'écran montre l'application réelle sur
macOS, avec l'IA pilotée par le prompt que vous pouvez lire dans le panneau.

### 1 · Docs — ouvrez et modifiez des `.docx` avec une IA que vous pouvez vérifier

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs affichant une page de rapport annuel à deux colonnes avec une image de couverture pleine largeur, un tableau de KPI ombré, un en-tête et un pied de page, à un zoom de 80 % avec le panneau IA réduit"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs : une présentation d'entreprise avec une image de bannière ; l'IA a resserré la section Overview et inséré une nouvelle section à puces, et le panneau propose une annulation en un clic"></td>
</tr>
<tr>
<td><b>Ouvre le fichier comme Word le met en page</b> — sections à deux colonnes, images pleine page, tableaux ombrés, en-têtes et pieds de page, pagination fondée sur les métriques de ligne de Word. Styles, commentaires, suivi des modifications, équations, annotations manuscrites et contrôles de contenu font l'aller-retour sans être altérés. Un onglet <b>Mailings</b> transforme le document en modèle de fusion : choisissez une liste de destinataires <code>.xlsx</code> ou <code>.csv</code>, insérez de vrais <code>MERGEFIELD</code>, prévisualisez enregistrement par enregistrement, puis fusionnez en un seul document ou en un <code>.docx</code> par enregistrement.</td>
<td><b>Demandez la modification</b> — l'IA lit les blocs dont elle a besoin, réécrit la section Overview et insère une nouvelle section à puces. Chaque intervention de l'IA est un instantané que vous pouvez annuler ; avec le <b>suivi des modifications</b> activé, les changements arrivent sous forme de révisions au style de Word. Demandez plutôt une carte mentale et la réponse est un diagramme interactif de tout le document : branches repliables, zoom et déplacement, un clic sur un nœud pose une question complémentaire, et les citations renvoient au bloc d'où elles proviennent.</td>
</tr>
</table>

### 2 · Sheets — des `.xlsx` avec des formules et des graphiques vivants, pas des chiffres collés

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets : l'IA a ajouté une feuille Summary avec le chiffre d'affaires par région et par catégorie à l'aide de formules SUMIF, ainsi qu'un graphique en colonnes, et indique 43 modifications appliquées avec un bouton Annuler"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets : interrogée sur la région ayant généré le plus de chiffre d'affaires au T2, l'IA répond Europe avec la répartition par catégorie et cite les cellules utilisées sous forme de liens, à côté de la feuille Orders"></td>
</tr>
<tr>
<td><b>Construisez-la</b> — à partir d'une seule phrase, l'agent ajoute une feuille Summary avec de vraies formules <code>SUMIF</code> par région et par catégorie, insère un graphique en colonnes, et applique les 43 modifications sous forme d'un seul lot annulable.</td>
<td><b>Interrogez-la</b> — les questions sur le classeur reviennent avec le raisonnement et les cellules exactes utilisées, présentées comme des citations cliquables. En arrière-plan : un moteur `.xlsx` Rust maison, des tableaux croisés dynamiques, des segments, une mise en forme conditionnelle, le traçage des formules, et des images intégrées dans les cellules sous forme de valeurs enrichies natives d'Excel — Excel les rouvre toujours dans leur cellule. Les notes de cellule peuvent comporter une image, affichée sous la fenêtre de la note.</td>
</tr>
</table>

### 3 · Slides — d'un prompt à un jeu de diapositives `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="Time-lapse de GenOffice Slides générant le deck investisseurs Aurora Home : l'IA planifie la trame narrative dans le panneau, les diapositives apparaissent une à une sur le canevas, et le deck terminé se conclut sur la demande finale" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides : la diapositive de couverture d'un jeu de diapositives Aurora Home pour investisseurs généré par l'IA sur le canevas, avec le prompt original d'une ligne et le résumé de l'IA de ce qu'elle a construit dans le panneau"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides : la diapositive de clôture, designée, du même jeu de 11 diapositives, avec le bandeau de miniatures à gauche et le panneau IA résumant la trame narrative"></td>
</tr>
<tr>
<td><b>Une ligne en entrée</b> — « Créer un jeu de 10 diapositives pour un pitch investisseur pour Aurora Home… ». GenOffice planifie la trame narrative, recherche les chiffres, et rédige chaque diapositive directement sur le canevas sous forme d'un véritable `.pptx`.</td>
<td><b>Un jeu de diapositives fini en sortie</b> — onze diapositives designées avec une typographie et une iconographie cohérentes, et un appel à l'action final ; continuez à modifier avec les masques, les mises en page, les guides intelligents et le recadrage non destructif, ou demandez au panneau de restyliser, réécrire et réorganiser. Insérez un <code>.glb</code> et c'est un vrai modèle 3D : faites-le tourner en le glissant dans l'éditeur ; stocké comme PowerPoint stocke la 3D, il reste 3D dans PowerPoint.</td>
</tr>
</table>

**Slide Show → Record** narre le deck diapositive par diapositive, avec pause
et reprise. La narration et les durées d'avancement automatique qu'il mesure
sont enregistrées dans le `.pptx`, et PowerPoint les rejoue de la même façon.
Pour que le deck soit plutôt narré à votre place, voir [Des diapositives qui se
présentent toutes seules](#narrated-video).

### 4 · PDF — modifiez le texte d'un PDF sur place, convertissez un PDF en Word en local

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF : le mode Modifier le texte délimite chaque bloc de texte de la page pour une modification sur place tandis que le panneau IA répond à une question sur le rapport avec des citations de page"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs affichant un document Word converti localement à partir du PDF de bilan trimestriel Helios, ouvert dans un second onglet à côté du PDF d'origine"></td>
</tr>
<tr>
<td><b>Modifiez à l'intérieur de la page</b> — le mode Modifier le texte délimite chaque bloc de texte pour une nouvelle saisie sur place ; le flux de contenu est réécrit via PDFium avec les polices d'origine, et non par une annotation de recouvrement. Interrogez l'IA sur un long rapport et obtenez des réponses avec citations de page.</td>
<td><b>Convertissez en local</b> — <b>Convertisseur PDF → PDF vers Word</b> produit un `.docx` modifiable qui s'ouvre dans Docs à côté de la source, avec titres, lignes de statistiques et paragraphes intacts. Les cibles Excel et PowerPoint fonctionnent de la même façon ; les pages scannées passent par l'OCR du système.</td>
</tr>
</table>

### 5 · HTML — un générateur IA de pages et d'interfaces, avec un brief de design d'abord

Indiquez à quoi sert la page et à qui elle s'adresse. L'IA propose d'abord un
**brief de design** — accroche, palette, typographie et orientations
stylistiques — puis construit un fichier `.html` autonome à partir de ces
jetons.

<img src="../assets/readme/html-restyle-motion.webp" alt="Time-lapse de GenOffice HTML relookant la page d'accueil Lumen : une seule requête Restyle dans le panneau transforme la page sombre Midnight Studio en version chaleureuse Solar Daybreak, tandis que chaque section et tout le contenu restent en place" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML : une page de destination générée pour une lampe de bureau solaire dans l'orientation sombre Midnight Studio, affichée dans l'aperçu en direct avec le panneau IA résumant la page qu'elle vient de construire"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="La même page de destination Lumen restylisée par l'IA dans l'orientation chaude Solar Daybreak : fond papier, titres en serif et une couleur d'accent orange, avec toutes les sections et tout le texte conservés"></td>
</tr>
<tr>
<td><b>Générée à partir d'un seul prompt</b> — une accroche audacieuse, des cartes de fonctionnalités, une grille tarifaire et un formulaire de liste d'attente pour Lumen, construits dans l'orientation Midnight Studio. Cliquez sur n'importe quel élément pour le restyliser, double-cliquez pour modifier le texte, ou passez à la vue source CodeMirror.</td>
<td><b>Même design, nouvelle orientation</b> — une seule demande de <b>restylisation</b> remplace les jetons du brief et la page suit : papier chaud, serif éditorial, accent orange soleil, rien n'est réécrit. Présentez en plein écran, ou exportez en PDF ou en document Word natif et modifiable.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML : un tableau de bord personnel généré pour un designer freelance dans un style lin chaleureux, avec un rail latéral gauche, une salutation en serif et quatre cartes de métriques"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML : un rapport de données sur le marché des véhicules électriques généré dans un style broadsheet, avec un bandeau de titre en serif, un chiffre principal de 17,3 millions et une ligne de statistiques"></td>
</tr>
<tr>
<td><b>Maquettes d'interface</b> — le modèle de démarrage « tableau de bord personnel » transforme un persona en une mise en page fonctionnelle : rail latéral, salutation, sparkline d'heures facturables, cartes de factures et de taux d'occupation, tout en vrai HTML que vous pouvez confier à un développeur.</td>
<td><b>Récits de données</b> — le modèle de démarrage « rapport de données » construit un broadsheet éditorial : bandeau de titre en serif, un chiffre principal, une ligne de statistiques séparée par une règle, des graphiques SVG intégrés et une note méthodologique.</td>
</tr>
</table>

### 6 · Markdown — un éditeur par blocs sur du `.md` brut, avec Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown : un paragraphe sélectionné affiche une bulle Ask AI avec une instruction saisie et des puces de suggestion telles que Polish, Make more concise, Expand et Fix grammar, ainsi que des boutons Send now et Add to queue"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown affichant un document de notes de lancement avec un tableau, un diagramme de flux Mermaid et une liste de tâches, avec les prompts de démarrage du panneau IA à gauche"></td>
</tr>
<tr>
<td><b>Demandez à l'IA à propos d'une sélection</b> — sélectionnez n'importe quel passage et une puce <b>Ask AI</b> apparaît : saisissez une instruction ou choisissez une suggestion, envoyez-la immédiatement, ou mettez en file plusieurs modifications ancrées et exécutez-les en une seule passe. La même entrée existe dans chaque application.</td>
<td><b>Rendu, enregistré en Markdown brut</b> — titres, listes, tableaux, images, blocs de code et diagrammes Mermaid dans un éditeur par blocs Tiptap, réécrits en `.md` brut, avec un export <b>Markdown → Word</b> entièrement local.</td>
</tr>
</table>

**Notes liées, à la manière d'Obsidian.** Les `[[wiki links]]` mènent d'un
clic à la note qu'ils désignent, la saisie de `[[` propose la complétion des
noms de notes, et `![[…]]` intègre une note ou une image au fil du texte. Un
panneau **Backlinks** liste toutes les notes qui pointent vers la note
ouverte, et la vue **Graph** cartographie les liens de tout le coffre.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Recherche — trouvez le fichier qui répond à la question, avec TypeSafe Jev

Chaque fichier de votre dossier de travail est indexé en local : les noms,
les dossiers et le texte extrait des fichiers Word, Excel, PowerPoint, PDF,
Markdown et HTML, dans un index plein texte SQLite avec une tokenisation
adaptée au CJK. Activez **Reclassement Jev** et les 20 premiers résultats
locaux sont jugés par
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
le modèle System One qui renvoie un score de pertinence calibré par document
en un seul appel au lieu de générer du texte. La liste est réordonnée selon
ce score ; si l'appel échoue ou expire, l'ordre local est conservé.

<img src="../assets/readme/search-jev-motion.webp" alt="Enregistrement d'écran de l'écran d'accueil de GenOffice : la saisie de laptop refresh policy liste d'abord une politique de cache du navigateur, un plan de refonte de marque et un calendrier d'actualisation de tableaux de bord, tandis que le document des standards d'équipement arrive en dernier ; la page Paramètres montre le Reclassement Jev activé sous IA Médias et Recherche avec le point de terminaison TypeSafe ; la même recherche affiche ensuite le document des standards d'équipement en premier, avec un badge Jev à côté du nombre de résultats" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Deux listes de résultats côte à côte pour la requête laptop refresh policy : sans Jev, le calendrier d'actualisation des tableaux de bord, le plan de refonte de marque et la politique d'actualisation du cache du navigateur arrivent en tête et le document des standards d'équipement de l'entreprise est cinquième ; avec Jev, le document des standards d'équipement, qui fixe le cycle de remplacement des ordinateurs portables à trois ans, est premier"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="Paramètres de GenOffice, page IA Médias et Recherche : le bloc Recherche de fichiers locaux avec le commutateur Reclassement Jev, le choix du point de terminaison entre OpenRouter et TypeSafe, et le champ de la clé d'API"></td>
</tr>
<tr>
<td><b>Mêmes mots, réponses différentes</b> — « laptop refresh policy » correspond mot pour mot à une politique d'actualisation du cache du navigateur, à un plan de refonte de marque et à un calendrier d'actualisation de tableaux de bord, si bien que le classement plein texte les place en tête. Jev lit les extraits et fait remonter au sommet le document des standards d'équipement, celui qui fixe le cycle de remplacement de trois ans. Le badge <b>Jev</b> à côté du nombre de résultats indique quand l'ordre vient du modèle.</td>
<td><b>Désactivé par défaut, un seul commutateur pour l'activer</b> — Paramètres → IA Médias et Recherche → Recherche de fichiers locaux. Choisissez OpenRouter ou TypeSafe en direct, collez une clé, cliquez sur Tester la connexion. Ce n'est que lorsque le commutateur est activé que des extraits des premiers résultats quittent l'appareil ; l'index lui-même ne le quitte jamais.</td>
</tr>
</table>

### 8 · Ask AI — vos fichiers marqués d'une étoile, des réponses sourcées

Marquez d'une étoile les fichiers avec lesquels vous travaillez et **Ask
AI**, sur l'écran d'accueil, les traite comme une base de connaissances.
Posez une question en langage courant ; l'agent cherche dans les fichiers
marqués, lit ceux dont il a besoin et répond avec une citation après chaque
affirmation. Cliquez sur une citation et le fichier s'ouvre dans la bonne
application. Joignez des fichiers à la question par glisser-déposer, par
collage ou depuis le menu **+** — les images sont transmises au modèle comme
entrée visuelle — et chaque question est conservée comme une conversation à
part entière : passez de l'une à l'autre, démarrez-en une nouvelle,
supprimez-en une, la liste survit à un redémarrage.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Enregistrement d'écran de Ask AI dans GenOffice : la question quick summary, what drove our Q3 growth and how did Asia-Pacific perform est saisie sur l'écran d'accueil ; l'agent lit deux fichiers marqués d'une étoile et répond avec le lancement d'Aurora X1 et l'expansion en Asie-Pacifique, chaque affirmation étant suivie d'une puce de citation nommant le rapport trimestriel ou le classeur des ventes régionales ; un clic sur la puce du classeur l'ouvre dans Sheets avec la ligne Asie-Pacifique surlignée" width="100%">

Ask AI interroge le même index plein texte local que la
[Recherche](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
et lit les fichiers page par page, si bien que le modèle ne voit que les
résultats et les passages qu'il a demandés, via le fournisseur que vous avez
choisi. Il peut aussi appeler la CLI `genoffice` intégrée pour créer des
fichiers de toutes pièces ; chacun apparaît sous forme de carte d'artefact
sous la réponse, et un clic l'ouvre.

### 9 · CLI — votre agent de codage pilote GenOffice, sur votre machine

GenOffice embarque une ligne de commande `genoffice` et un skill d'agent.
Installez le skill et Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode ou Windsurf peuvent créer, convertir, lire et modifier de vrais
fichiers Office via les mêmes moteurs que les applications, sans ouvrir de
fenêtre.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides affichant un deck de huit diapositives sur le Système solaire qu'un agent de codage a construit via la ligne de commande genoffice : la diapositive de couverture sur le canevas, huit miniatures à gauche et le panneau IA ouvert" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Les huit diapositives rendues du deck Système solaire côte à côte : couverture, chronologie de l'exploration, quatre chiffres clés, graphique en barres des diamètres planétaires, mondes rocheux contre géantes, le chiffre phare des 99,8 % du Soleil, la grille des quatre géantes et les points à retenir"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="GenOffice, page Réglages → Intégrations : le skill genoffice installé dans Claude Code, avec des boutons Installer à côté de Codex et Cursor"></td>
</tr>
<tr>
<td><b>Un seul prompt à votre agent</b> — « Construis un deck de huit diapositives sur le Système solaire. » L'agent lit le skill, écrit une feuille de style, un plan et une spécification de page par diapositive, génère les deux photos avec <code>genoffice image</code>, et laisse <code>genoffice slides check</code> rejeter tout ce qui déborde ou se chevauche avant que <code>genoffice create</code> n'assemble le <code>.pptx</code> et que <code>slides render</code> ne renvoie un PNG par diapositive à examiner.</td>
<td><b>Installez une fois, depuis Réglages → Intégrations</b> — GenOffice liste les agents de codage qu'il trouve sur cet ordinateur et écrit le skill dans chacun de ceux que vous choisissez. Ou téléchargez le skill en zip, ou lancez <code>npx skills add genspark-ai/genoffice</code>. Les commandes et le flux de travail complet sont dans <a href="#command-line-and-agent-skill">Ligne de commande et skill d'agent</a>.</td>
</tr>
</table>

### 10 · MCP — les mêmes outils via le Model Context Protocol

Chaque commande `genoffice` est aussi un outil MCP. Claude Code, Claude
Desktop, Cursor et tout autre client MCP peuvent démarrer `genoffice mcp`
eux-mêmes, sans skill à installer ni fenêtre à ouvrir, et obtiennent 29
outils ainsi que les références d'opérations sous forme de ressources. Un
second serveur HTTP dans l'application permet à un agent de construire un
document Word dans un onglet d'éditeur visible pendant que vous regardez.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Time-lapse de Claude Code construisant un dossier d'investissement de huit diapositives sur les énergies renouvelables via le serveur MCP de genoffice : recherche des figures et des photos, vérifie chaque image candidate avec media, deck_start écrit la feuille de style et le plan, deck_page ajoute une page vérifiée à la fois, deck_build assemble le .pptx et slides_render renvoie une image de chaque diapositive ; le deck terminé s'ouvre ensuite dans GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides affichant le deck Renewable Energy 2026 de huit diapositives que Claude Code a construit via le serveur MCP de genoffice : la diapositive de couverture avec une photographie d'un parc éolien sur le canevas et huit miniatures à gauche"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="GenOffice, page Réglages → Intégrations, partie MCP : la commande claude mcp add en une ligne pour Claude Code, le bloc JSON pour Cursor, Claude Desktop et d'autres clients MCP, et l'option de serveur HTTP local en dessous"></td>
</tr>
<tr>
<td><b>Un prompt, 38 appels d'outils, aucun terminal</b> — « Construis un dossier d'investissement de huit diapositives sur les énergies renouvelables en 2026, avec une vraie photo en couverture et partout où une photo est utile. » L'agent récupère les figures et les photos avec <code>search</code>, demande à <code>media</code> si chaque image candidate est une véritable photographie, appelle <code>deck_start</code> avec une feuille de style et un plan, puis <code>deck_page</code> une fois par diapositive ; chaque page est vérifiée par rapport au plan et à la palette avant d'être conservée, <code>deck_build</code> assemble le <code>.pptx</code>, <code>slides_audit</code> recherche les débordements, <code>slides_render</code> renvoie un PNG par diapositive sous forme de contenu image que le modèle peut regarder, et <code>deck_replace</code> retravaille les trois pages qui ne lui plaisaient pas.</td>
<td><b>Connectez-vous une fois, depuis Réglages → Intégrations</b> — copiez la ligne <code>claude mcp add</code> pour Claude Code, ou le bloc JSON dans Cursor, Claude Desktop ou tout autre client MCP. L'option B active le serveur HTTP local pour l'éditeur Word visible. Les deux sont décrites dans <a href="#mcp-server">Serveur MCP</a>.</td>
</tr>
</table>

### 11 · Anciens fichiers — les `.doc`, `.xls` et `.ppt` des années 2000 s’ouvrent aussi

Un `.doc` Word 97–2003, un `.xls` Excel ou un `.ppt` PowerPoint s’ouvre sous forme de copie convertie `.docx`, `.xlsx` ou `.pptx`, créée sur votre machine ; le fichier d’origine n’est jamais modifié. Les images, tableaux, formules, formats de nombre, remplissages et la mise en page sont conservés. Ce que chaque format conserve et ce qu'il perd est détaillé dans [Les anciens fichiers et les fichiers ODF s'ouvrent comme des copies converties](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Accéléré de GenOffice ouvrant trois fichiers d'un rapport annuel fictif de 2004 : un .ppt de six diapositives parcouru dans Slides, un .doc avec une image de couverture et un tableau ombré défilant dans Docs, et un tableau de ventes .xls avec des totaux dans Sheets ; puis une diapositive affichée côte à côte, le .ppt d'origine dans PowerPoint à côté de la présentation convertie dans GenOffice" width="100%">

### 12 · Tableau blanc — d’une phrase à un diagramme, que l’IA continue de modifier

Décrivez un système, un processus ou une équipe et l’IA le dessine sur le tableau sous forme d’objets que vous pouvez déplacer et restyler : organigrammes de flux, couloirs, organigrammes, cartes mentales, architectures en couches et diagrammes de séquence. Demandez encore et elle recolore, déplace, relie ou annote ce qui s’y trouve déjà. Les dessins Visio `.vsdx` s’ouvrent en objets modifiables, les fichiers Mermaid, draw.io et Excalidraw s’importent, et un tableau s’exporte en PNG, SVG, PDF ou Visio — ou part directement dans une page Docs ou une diapositive Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Accéléré du tableau blanc GenOffice : une phrase dans le panneau IA devient un diagramme d’architecture de boutique en ligne à quatre niveaux ; une deuxième demande passe le chemin de paiement en orange et ajoute un pense-bête ; le panneau d’export insère ensuite le tableau dans une nouvelle présentation Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="Tableau blanc GenOffice : le diagramme d’architecture avec le chemin de paiement en orange et un pense-bête, à côté du panneau IA et des modifications appliquées"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides : une nouvelle présentation avec l’image du diagramme du tableau sur la première diapositive"></td>
</tr>
<tr>
<td><b>Modifier en demandant</b> — « Passe en orange tout ce qui se trouve sur le chemin de paiement et ajoute un pense-bête à côté du diagramme. » La réponse liste ce qui va changer (<i>Edit 4 · Add 1</i>) et rien ne bouge tant que vous n’appliquez pas.</td>
<td><b>Du tableau à la présentation</b> — Export board → Insert into Slides place une image du tableau sur une diapositive. Le même panneau exporte en PNG, SVG, PDF et Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Pourquoi GenOffice

- **Open source**, licence Apache-2.0, développé au grand jour sur GitHub.
- **À vous de l'exécuter.** Applications natives pour macOS, Windows et
  Linux ; les fichiers restent sur votre disque et chaque modification,
  enregistrement et conversion s'effectue sur votre machine.
- **De vrais fichiers Office.** `.docx`, `.xlsx` et `.pptx` natifs, préservés
  au bit près : les parties du fichier non modifiées sont copiées telles
  quelles.
- **Une IA qui modifie le document lui-même.** Suivi des modifications dans
  Docs, formules et graphiques vivants dans Sheets, diapositives dessinées
  directement sur le canevas, chaque étape de l'IA laissant un instantané que
  vous pouvez restaurer.
- **Votre modèle, votre clé.** Connectez-vous avec Genspark, ou apportez une
  clé pour Claude, OpenAI, Gemini, DeepSeek et d'autres, serveurs locaux et
  tout point de terminaison compatible OpenAI inclus.
- **Le PDF fait sérieusement.** Modifiez le texte directement dans la page,
  et convertissez le PDF en Word, Excel ou PowerPoint en local, avec OCR
  système pour les scans.
- **Markdown et HTML aussi**, avec le même panneau IA et un export local vers
  Word.
- **Une recherche qui trouve la réponse, pas le mot-clé.** Recherche plein
  texte dans tous les documents de vos dossiers, indexés en local, avec un
  reclassement optionnel par TypeSafe Jev, le modèle de jugement System One.
- **Ask AI sur l'ensemble de vos fichiers.** Marquez d'une étoile les
  fichiers qui comptent et posez vos questions en langage courant ; chaque
  réponse cite le fichier dont elle provient, à un clic de là.
- **Skills.** Des skills prêts à l’emploi ou votre propre `SKILL.md`, joints depuis le menu **+** de n’importe quel panneau IA.
- **Scriptable.** Une ligne de commande `genoffice`, un skill d'agent et un
  serveur MCP mettent chaque moteur au service de Claude Code, Claude
  Desktop, Codex, Cursor et d'autres agents, toujours en local.
- **Gratuit**, pour les particuliers comme pour les équipes.

## Moteurs IA

**Connectez-vous avec Genspark** et il n'y a rien à configurer : les appels
aux modèles passent par le proxy Genspark (familles Claude, GPT et Gemini) et
les agents ont accès à la recherche web et d'images, à la génération
d'images, et à l'analyse d'images, d'audio et de vidéo.

**Ou utilisez votre propre clé.** Paramètres → IA propose Claude, OpenAI,
Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow, PPIO, Command Code
et OpenCode Zen/Go, ainsi qu'un emplacement personnalisé pour tout point de
terminaison compatible OpenAI (URL de base + clé), y compris les serveurs de
modèles locaux. La recherche et les médias disposent de leurs propres
fournisseurs par fonctionnalité sous **IA Médias et Recherche** : Serper,
Serply, SearchApi, Tavily, Parallel, Keenable, Exa ou Firecrawl pour la
recherche web, et OpenAI, Gemini, Doubao/Seedream, GLM, Grok, Qwen, MiniMax,
Stability, FLUX ou tout point de terminaison d'images compatible OpenAI pour
la génération d'images et l'analyse d'images/vidéos, ainsi que DeepSeek V4.1
Flash pour l'analyse d'images.

**TypeSafe Jev** reclasse la recherche de fichiers de l'écran d'accueil.
Sous **IA Médias et Recherche → Recherche de fichiers locaux**, activez le
Reclassement Jev et choisissez un point de terminaison :
[OpenRouter](https://openrouter.ai/typesafe) (modèle `typesafe/jev-1.13`) ou
l'API de TypeSafe. La clé n'est stockée que sur cet appareil. Il est
désactivé par défaut ; une fois activé, les extraits des 20 premiers
résultats locaux sont envoyés pour évaluation et rien d'autre ne quitte la
machine.

**Parallel** fonctionne sans compte : son Search MCP gratuit (à débit
limité) est la recherche web par défaut dès qu'aucune connexion Genspark ni
clé de recherche n'est configurée, et il passe avant le scraping de
DuckDuckGo. Sélectionnez Parallel sous Recherche web et saisissez une clé
[Parallel](https://platform.parallel.ai/) pour utiliser la Search API à la
place. Keenable fonctionne lui aussi sans clé ; une clé ne fait qu'élever
les limites de débit.

Toute la suite propose les thèmes clair, sombre et système. Les thèmes ne
changent que ce qui est affiché à l'écran : les exports, les impressions et
les fichiers enregistrés conservent toujours les couleurs propres au
document.

## <a id="skills"></a>Skills

Un skill est un `SKILL.md` qui explique à l’IA comment bien faire une tâche : un rapport hebdomadaire, un NDA, un plan de cours.
GenOffice en fournit une sélection et accepte les vôtres, au même format que celui des agents de codage.

- **Réglages → Skills.** **Installer** un skill recommandé, ou **Importer** un dossier, un zip ou un seul `SKILL.md`. Rien n’est exécuté à l’import. L’onglet **Tout** liste tout le catalogue recommandé au même endroit, avec des descriptions dans la langue de l’application.
- **Dans une conversation.** Ouvrez le menu **+** à côté du champ de saisie d’un panneau IA, choisissez **Skills**, cochez-en un, envoyez. Le skill n’accompagne que ce message.

---

## <a id="command-line-and-agent-skill"></a>Ligne de commande et skill d'agent

Tout ce que les applications peuvent faire à un fichier, la ligne de commande
`genoffice` peut le faire depuis un terminal : inspecter, convertir, créer,
lire et modifier du Word, de l'Excel, du PowerPoint, du PDF, du Markdown et
du HTML sur les mêmes moteurs, sans interface graphique. Elle s'installe avec
GenOffice, n'a besoin d'aucun runtime propre et n'envoie jamais un document
où que ce soit. Associée au **skill d'agent** fourni, elle transforme un
agent de codage en un ouvrier documentaire qui produit de vrais fichiers
Office plutôt que des approximations en Markdown.

**Fonctionne avec :** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode et Windsurf dès l'installation, tout autre agent qui lit des
skills, et, via le [serveur MCP](#mcp-server), Claude Desktop et tout client
MCP.

### Installer le skill

| Comment                                        | Ce qui se passe                                                                                                                                                                                                   |
| ---------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Réglages → Intégrations** dans l'application | Liste les agents trouvés sur cet ordinateur ; un clic écrit le skill dans chacun de ceux que vous choisissez. Un bouton **Mettre à jour** apparaît lorsqu'une version de GenOffice embarque un skill plus récent. |
| **Télécharger en zip** sur la même page        | Le format que claude.ai, les applications de bureau Claude et d'autres assistants acceptent comme skill téléversé.                                                                                                |
| `npx skills add genspark-ai/genoffice`         | Installe depuis ce dépôt dans tout agent compatible avec les skills.                                                                                                                                              |

Ouvrez ensuite une nouvelle conversation et demandez un document. Le skill
apprend à l'agent quand recourir à `genoffice`, comment lire un fichier avant
de le modifier, et comment vérifier son propre travail.

### Démarrage rapide depuis le terminal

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

Chaque commande affiche un résumé d'une ligne, ou un seul objet JSON avec
`--json`. Les modifications sont atomiques : une opération rejetée laisse le
fichier intact et renvoie une erreur guidée. `genoffice help` liste les
commandes actuellement disponibles ; la référence complète se trouve dans
[packages/cli/README.md](../../packages/cli/README.md).

### Ce que l'agent exécute réellement

Le deck Système solaire de la [démonstration](#demo) a demandé un seul
prompt dans Claude Code. En coulisses, l'agent a suivi le flux de travail par
étapes du skill, et la CLI a vérifié chaque étape avant de passer à la
suivante :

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

Aucun appel à un modèle n'a lieu dans `genoffice` : l'agent réfléchit, la CLI
construit et vérifie, et le résultat s'ouvre dans GenOffice ou PowerPoint
comme un `.pptx` ordinaire.

### <a id="mcp-server"></a>Serveur MCP

Les mêmes commandes sont disponibles comme outils
[Model Context Protocol](https://modelcontextprotocol.io), pour les
assistants qui ne peuvent pas exécuter de terminal ou auxquels vous
préférez ne pas en donner un. Il existe deux façons de vous connecter,
toutes deux présentées avec des extraits prêts à copier dans
**Réglages → Intégrations → MCP** :

| Voie                                 | Ce que c'est                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **A · `genoffice mcp`** (recommandé) | Un serveur stdio que l'assistant démarre lui-même ; GenOffice n'a pas besoin d'être ouvert. Un outil par commande (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) plus le flux de deck par étapes `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Les opérations, les spécifications et le Markdown sont passés en ligne, donc un client sans système de fichiers fonctionne quand même. |
| **B · Serveur HTTP local**           | Tourne dans l'application GenOffice sur `http://127.0.0.1:3093/mcp` (Streamable HTTP, avec SSE hérité). Ses outils pilotent un onglet d'éditeur Word visible : `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, et vous regardez le document prendre forme. Désactivé par défaut ; activez-le dans le même panneau de réglages.                                                                                                                                                                           |
| **C · `genoffice mcp --http`**       | Le jeu d'outils stdio sous forme de serveur Streamable HTTP pour des clients sur d'autres machines : un conteneur, un bac à sable, une machine partagée sur votre réseau. Les fichiers voyagent avec les appels : `PUT /files/<name>` en téléverse un et renvoie une URL, chaque paramètre `file` accepte une URL http(s), et un outil qui écrit un fichier le restitue sous forme d'URL de téléchargement et, s'il est petit, avec ses octets comme ressource MCP. `--host 0.0.0.0` l'ouvre au réseau, `--token` le protège.                                |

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

En HTTP, chaque session reçoit un dossier de travail privé, les chemins
relatifs et les dossiers de deck y sont résolus, `open` n'est pas proposé
et, tant que `GENOFFICE_ALLOWED_ROOTS` n'est pas défini, les outils ne
peuvent pas sortir du stockage de fichiers propre au serveur. `render`,
`convert` vers PDF et `create_pdf` lancent toujours un processus GenOffice
masqué ; un hôte sans écran a donc besoin de l'application installée et
d'un affichage virtuel (`xvfb-run`).

`genoffice` désigne ici la CLI fournie dans l'application (sur macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice` ; le panneau
de réglages affiche le chemin exact de votre installation). Le serveur
embarque ses propres instructions de workflow et expose les références
d'opérations comme ressources `genoffice://guide/*`, donc aucun skill n'est
nécessaire ; le skill et le serveur MCP peuvent coexister, et l'assistant
en choisit un. Les fonctionnalités cloud (`search`, `image`, `media`)
passent toujours par le fournisseur configuré dans GenOffice ; tout le
reste tourne en local, et `GENOFFICE_ALLOWED_ROOTS` limite chaque outil aux
dossiers que vous indiquez.

Le deck sur les énergies renouvelables de la [démonstration](#demo), c'est
à quoi ressemble, côté protocole, un seul prompt dans Claude Code avec
uniquement le serveur MCP `genoffice` connecté :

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

Trente-huit appels, environ treize minutes, et l'assistant n'a jamais
touché de terminal : les figures, les photos, les guides, les vérifications
et les rendus ont tous voyagé sous forme de résultats d'outils MCP. Seuls
`search` et `media` ont quitté la machine, vers le fournisseur configuré
dans GenOffice.

## <a id="download"></a>Télécharger

| Plateforme                           | Prérequis                                             | Téléchargement                                                                                |
| ------------------------------------ | ----------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon (arm64)    | macOS 11+                                             | [Dernier `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)            |
| **macOS** — Intel (x64)              | macOS 11+                                             | [Dernier `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)              |
| **Windows** (x64, la plupart des PC) | Windows 10+, Intel/AMD                                | [Dernier installateur `-x64.exe`](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** sur Arm (ARM64)          | Windows 11 sur Arm (Snapdragon X et similaires)       | [Dernier installateur `-arm64.exe`](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64, glibc 2.34+ (Ubuntu 22.04 ou plus récent)     | [Dernier `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                    |
| **Linux** — Fedora / RHEL / openSUSE | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [Dernier `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                    |
| **Linux** — autres distributions     | x86_64, glibc 2.34+, FUSE 2                           | [Dernier `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)               |

Toutes les versions proviennent de `main` ; les installateurs macOS et
Windows sont signés. Les versions plus anciennes se trouvent sur la page des
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Installation sur Linux</b></summary>

Le paquet deb s'installe avec apt — il récupère les dépendances et ajoute
GenOffice au menu des applications :

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Sur Fedora / la famille RHEL / openSUSE, installez plutôt le paquet rpm :

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

Les paquets deb et rpm ajoutent aussi des modèles vierges pour Dolphin, le
gestionnaire de fichiers de KDE Plasma : clic droit dans un dossier →
**Create New** propose _GenOffice Document_, _GenOffice Spreadsheet_ et
_GenOffice Presentation_. Ils se trouvent dans `/usr/share/templates` et
sont supprimés avec le paquet.

L'AppImage s'exécute sur place : installez le runtime FUSE 2
(`sudo apt install libfuse2` ; sur Ubuntu 24.04 le paquet se nomme
`libfuse2t64`), rendez le fichier exécutable, puis lancez-le :

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Sur un Chromebook, les mêmes paquets s’exécutent dans l’environnement Linux (Crostini) — les détails sont dans [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Fonctionnement

Sept applications Electron — Docs, Sheets, Slides, PDF, Markdown, HTML et la
coquille à onglets — partagent une même couche moteur composée de paquets
TypeScript purs, ainsi qu'un sidecar Rust pour le `.xlsx`. Le fichier
d'origine est toujours la source de vérité : les modifications sont
appliquées sous forme de correctifs ciblés, et tout ce que l'éditeur n'a pas
touché survit à l'aller-retour sans altération.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

La visite guidée paquet par paquet (moteurs docx/pptx, `pdf2docx`,
`html2docx`, le cœur de l'agent et les fournisseurs) se trouve dans
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Les anciens fichiers et les fichiers ODF s'ouvrent comme des copies converties

Les formats que GenOffice ne sait pas réécrire — les anciens `.doc`/`.dot`
de Word, les `.hwp`/`.hwpx` de Hancom, le `.xls` d'Excel 97, le `.tsv`,
l'ancien `.ppt` de PowerPoint et la famille OpenDocument (`.odt`, `.ott`,
`.ods`, `.ots`, `.odp`, `.otp`) — sont des importations, pas des fichiers
natifs.
En ouvrir un le convertit, sur votre machine, en une copie `.docx`, `.xlsx`
ou `.pptx` et ouvre cette copie ; l'original n'est plus jamais relu et n'est
jamais écrit.

- Docs et Slides demandent d'abord où placer la copie (par défaut, le
  `.docx`/`.pptx` frère à côté de l'original), si bien que chaque
  enregistrement ultérieur y aboutit. Un `.ppt` est converti avec ses
  masques, la géométrie de ses formes, ses remplissages, ses images et la
  mise en forme de son texte, de sorte que le deck a l'aspect que PowerPoint
  lui donnait ; les notes, les animations, les transitions et les liens
  hypertextes ne sont pas encore repris.
- Sheets ouvre immédiatement le classeur converti et fait passer le premier
  enregistrement par Enregistrer sous, vers un nouveau `.xlsx`. Le `.csv`
  fait exception : il garde son identité et l'enregistrement réécrit les
  valeurs dans le `.csv`, comme le fait Excel.
- La conversion est à sens unique et peut abandonner des fonctionnalités que
  le format source possède mais pas l'OOXML. Les `.doc`, `.ppt`, `.hwp` et
  les formats ODF affichent une boîte de confirmation qui le signale ; cochez
  « La prochaine fois, convertir sans demander » pour la passer, et
  « Demander avant de convertir les anciens fichiers » dans Paramètres →
  Général la rétablit.

## Développement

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

L'application sheets a en outre besoin d'une chaîne d'outils Rust pour son
sidecar xlsx (`cargo` dans le PATH) ; `npm run build -w @genoffice/sheets` le
compile automatiquement. Consultez
[CONTRIBUTING.md](../../CONTRIBUTING.md) pour les vérifications que chaque
modification doit passer et la façon dont les pull requests sont intégrées.

## Communauté

GenOffice est en développement actif et vos retours contribuent à le
façonner.

- **Signalez un bug ou proposez une fonctionnalité** sur
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Rejoignez le salon de discussion GenOffice** sur
  [GenTeam](https://genoffice.ai/join) pour échanger avec l'équipe et les
  autres utilisateurs.
- **Suivez [@merrickbuilds](https://x.com/merrickbuilds) sur X** pour les
  notes de version, les démos et ce qui se prépare ensuite.
- **Mettez une étoile au dépôt** si GenOffice vous est utile — c'est la
  meilleure façon de soutenir le projet.

## FAQ

<details>
<summary><b>GenOffice est-il gratuit ?</b></summary>

Oui. GenOffice est gratuit et open source sous licence Apache-2.0 — pas
d'essai, pas de palier payant pour les applications elles-mêmes.

</details>

<details>
<summary><b>GenOffice peut-il ouvrir des fichiers Microsoft Word, Excel et PowerPoint ?</b></summary>

Oui. GenOffice ouvre et enregistre des fichiers natifs `.docx`, `.xlsx` et
`.pptx`. L'enregistrement préserve les octets : les parties du fichier que
vous n'avez pas modifiées sont réécrites telles quelles, si bien que vos
documents continuent de fonctionner dans Microsoft Office. Les anciens
fichiers `.doc`/`.dot`, `.xls` et `.ppt` s'ouvrent aussi, sous forme de
copies converties `.docx`/`.xlsx`/`.pptx` — voir [Les anciens fichiers et
les fichiers ODF s'ouvrent comme des copies
converties](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>GenOffice fonctionne-t-il hors ligne ?</b></summary>

L'édition de documents est entièrement locale — les fichiers ne quittent
jamais votre machine pour être ouverts, modifiés, enregistrés ou convertis.
Les fonctionnalités IA (agents, recherche, outils d'image) nécessitent une
connexion réseau, avec soit une connexion Genspark, soit votre propre clé
d'API de modèle.

</details>

<details>
<summary><b>GenOffice peut-il modifier des fichiers PDF ?</b></summary>

Oui — une véritable édition du texte et des images du PDF, qui réécrit le
flux de contenu de la page en préservant les polices d'origine, et non de
simples annotations de recouvrement.

</details>

<details>
<summary><b>GenOffice peut-il convertir un PDF en Word, Excel ou PowerPoint ?</b></summary>

Oui — entièrement en local : extraction au niveau des caractères via PDFium
combinée à une analyse de mise en page fondée sur la géométrie, sans service
cloud, sans envoi. Les pages scannées sont également prises en charge : sur
macOS et Windows, l'OCR du système les lit, si bien qu'elles sont converties
en texte modifiable plutôt qu'en image de page.

</details>

<details>
<summary><b>Puis-je utiliser mon propre modèle IA ou ma propre clé d'API ?</b></summary>

Oui. Outre la connexion Genspark sans clé, GenOffice prend en charge
l'utilisation de votre propre clé pour Claude, OpenAI, Gemini, DeepSeek,
Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty,
Opper, Cheaper Inference, Atlas Cloud et OpenCode Zen/Go, ainsi que tout point de terminaison compatible OpenAI — y compris les
serveurs de modèles locaux. La recherche, la génération d'images et
l'analyse d'images/vidéos utilisent leurs propres clés sous Paramètres → IA
Médias et Recherche.

</details>

<details>
<summary><b>Puis-je désactiver le panneau IA ?</b></summary>

Oui. Paramètres → IA comporte un commutateur **Show the AI sidebar** (Afficher
la barre latérale IA). Une fois désactivé, tous les éditeurs masquent la barre
latérale et les nouveaux documents cessent de l'ouvrir automatiquement. Une
action IA explicite — un bouton du ruban, un élément de menu — ouvre toujours
le panneau pour ce document, et sa fermeture le ramène à l'état masqué.

</details>

<details>
<summary><b>GenOffice peut-il convertir du HTML en Word ?</b></summary>

Oui — Exporter en Word dans l'application HTML produit un `.docx` natif et
modifiable, entièrement en local. La page est rendue dans le moteur Chromium
intégré puis réduite à de véritables structures Word : titres, paragraphes,
listes, tableaux, cartes, lignes de KPI, champs de formulaire et arrière-plans
de page ; seuls les éléments visuels sans équivalent Word (graphiques,
icônes, encadrés décorés) sont intégrés sous forme d'images.

</details>

<details>
<summary><b>Puis-je piloter GenOffice depuis Claude Code, Codex, Cursor ou un script ?</b></summary>

Oui. GenOffice installe une ligne de commande `genoffice` qui exécute les
mêmes moteurs sans interface graphique : inspectez, convertissez, créez,
lisez et modifiez des documents depuis un terminal ou un script, avec une
sortie `--json` pour les programmes. Le skill d'agent fourni apprend à
Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode et Windsurf
à l'utiliser ; installez-le depuis **Réglages → Intégrations**. Voir
[Ligne de commande et skill d'agent](#command-line-and-agent-skill).

</details>

<details>
<summary><b>GenOffice collecte-t-il des données ?</b></summary>

Les versions officielles empaquetées envoient par défaut des analyses
d'usage limitées, et vous pouvez désactiver ce signalement à tout moment sous
Paramètres → Général. Les analyses n'envoient jamais le contenu des
documents, les noms de fichiers, les chemins de fichiers, l'identité du
compte ou les adresses e-mail. Consultez
[GenOffice Privacy](../../PRIVACY.md) pour la liste complète des événements
et des données divulguées.

</details>

## Sécurité

Consultez [SECURITY.md](../../SECURITY.md) pour la posture de sécurité des
processus (isolation du renderer, validation IPC, contrôle des liens
externes) et les modèles de menace concernant le contenu généré par l'IA.

## Remerciements

GenOffice ne serait pas possible sans ces projets open source :

- [Electron](https://www.electronjs.org/) — le runtime de bureau pour chaque
  application.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — le cœur
  d'interface de feuille de calcul que Sheets étend.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, intégré
  via [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) — le
  moteur de flux de contenu derrière la véritable édition de texte et
  d'images des PDF.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) et
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — le rendu PDF et
  l'assemblage de documents.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  les éditeurs par blocs de Docs et Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — l'éditeur de source dans
  HTML.
- [Konva](https://konvajs.org/) — le rendu canevas pour Slides et les
  graphiques de Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — les métriques de
  mise en forme de texte pour les écritures complexes.
- [calamine](https://github.com/tafia/calamine) et
  [IronCalc](https://github.com/ironcalc/IronCalc) — les couches de lecture
  et de calcul du sidecar xlsx en Rust.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — le décodeur
  MicroType Express pour les polices PowerPoint intégrées, porté en
  TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — lit les documents `.hwp`
  binaires et les convertit en HWPX pour l'importation Hancom ; sa version
  WebAssembly embarque les crates Rust et le portage de hwp-extract de
  Volexity répertoriés dans les mentions tierces. « 한글 », « 한컴 », « HWP »
  et « HWPX » sont des marques déposées de Hancom Inc. ; GenOffice n'est pas
  affilié à Hancom.
- [React](https://react.dev/) (MIT) — la couche d'interface utilisateur de
  chaque application.
- [Mermaid](https://mermaid.js.org/) (MIT) et [KaTeX](https://katex.org/)
  (MIT) — les diagrammes et les formules mathématiques dans Markdown et
  Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — l'analyse des polices pour
  les métriques et la recherche de glyphes.
- [JSZip](https://stuk.github.io/jszip/) (MIT) et
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — les couches de conteneur OOXML et de XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — le jeu d'icônes des rubans.
- [electron-updater](https://www.electron.build/) (MIT) — les mises à jour
  intégrées à l'application.
- Les polices Liberation, Carlito, Caladea et Noto CJK (OFL/Apache-2.0) — les
  polices de document intégrées.

`npm run notices` régénère le résumé des licences tierces intégrées
(`tools/gen-third-party-notices.mjs`) ; toutes les dépendances d'exécution
sont sous licence MIT/Apache-2.0/BSD-3-Clause/OFL.

## Licence

GenOffice est distribué sous [licence Apache 2.0](../../LICENSE), avec une
exception : le répertoire `ee/` est réservé aux futurs modules d'entreprise
et est couvert par la [GenOffice Enterprise License](../../ee/LICENSE).

Les noms et logos GenOffice et Genspark sont des marques déposées de
Mainfunc, Inc. La licence Apache-2.0 n'accorde pas la permission de les
utiliser (voir la section 6) ; les forks doivent utiliser leur propre
identité visuelle.
