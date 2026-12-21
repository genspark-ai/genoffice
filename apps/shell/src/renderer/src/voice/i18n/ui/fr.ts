import type { zh } from './zh'

export const fr = {
  windowTitle: 'Commande vocale (expérimental)',
  takeoverBadge: 'Commande vocale en action · Esc pour arrêter',
  takeoverPaused: 'En attente pendant que vous utilisez la souris ou le clavier · Esc pour arrêter',
  micTurnOn: 'Activer le microphone',
  micTurnOff: 'Désactiver le microphone',
  idle: 'Prêt',
  listening: 'À l\u2019écoute',
  hearing: 'Je vous entends…',
  transcribing: 'Reconnaissance…',
  thinking: 'Traitement…',
  replying: 'Réponse vocale…',
  micOffState: 'Microphone désactivé — cliquez pour démarrer',
  noDocument: 'Aucun document ouvert',
  fastNotReady:
    'Le modèle rapide n\u2019est pas configuré. Connectez-vous à Genspark ou renseignez-le dans Paramètres \u203a Général \u203a Modèles de commande vocale.',
  asrNotReady:
    'La reconnaissance vocale n\u2019est pas configurée : seules les commandes saisies fonctionnent. Connectez-vous à Genspark ou renseignez-la dans Paramètres \u203a Général \u203a Modèles de commande vocale.',
  ttsNotReady:
    'Les réponses vocales ne sont pas configurées : les réponses s\u2019affichent uniquement en texte. Connectez-vous à Genspark ou renseignez-les dans Paramètres \u203a Général \u203a Modèles de commande vocale.',
  micDenied: 'L\u2019accès au microphone a été refusé.',
  micMissing: 'Aucun microphone trouvé. Branchez-en un, puis réessayez.',
  micBusy: 'Impossible d’ouvrir le microphone. Une autre application l’utilise peut-être.',
  micSilent:
    "Aucun son ne vient du microphone. Vérifiez qu'il n'est pas coupé ou choisissez-en un autre.",
  micBlockedWindows:
    'Windows bloque le microphone. Autorisez les applications de bureau à y accéder dans Paramètres > Confidentialité et sécurité > Microphone.',
  microphone: 'Microphone',
  placeholder: 'Ou saisissez une commande',
  attach: 'Joindre des fichiers',
  removeFile: 'Retirer',
  fileType: '{name} : ce type de fichier ne peut pas être joint.',
  fileSize: '{name} : le fichier est trop volumineux.',
  fileCount: '{name} : trop de fichiers sont joints.',
  send: 'Envoyer',
  stop: 'Arrêter la tâche en cours',
  clear: 'Effacer la conversation',
  stopped: 'Arrêté.',
  done: 'Terminé.',
  nothingDone: 'Rien n\u2019a été modifié. Essayez de le formuler autrement.',
  unfinished:
    'L\u2019opération s\u2019est arrêtée avant la fin. Vérifiez où elle en est, puis dites ce qu\u2019il reste à faire.',
  title: 'Modèles de commande vocale',
  asr: 'Reconnaissance vocale',
  tts: 'Réponses vocales',
  fast: 'Modèle rapide',
  genspark: 'Genspark',
  main: 'Modèle principal',
  custom: 'Personnalisé (compatible OpenAI)',
  voice: 'Voix',
  asrGenspark: 'Reconnaît pendant que vous parlez, via votre compte Genspark.',
  ttsGenspark: 'Voix fournies via votre compte Genspark.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast via votre compte Genspark. Comprend chaque commande et choisit l\u2019action.',
  fastMain:
    'Utilise le modèle choisi dans Modèle IA (actuellement : {model}). Il doit prendre en charge les appels d\u2019outils et l\u2019entrée image ; un modèle plus lent ralentit chaque commande.',
  fastMainNone: 'Aucun modèle n\u2019est encore configuré dans Modèle IA.',
  fastMainSignIn:
    'Le modèle choisi dans Modèle IA est celui de Genspark. Connectez-vous à Genspark ou choisissez-y un autre modèle.',
  asrUrlHint: 'Doit exposer /audio/transcriptions',
  ttsUrlHint: 'Doit exposer /audio/speech',
  fastUrlHint: 'Doit exposer /chat/completions avec appels d\u2019outils et entrée image',
  signedOut:
    'Vous n\u2019êtes pas connecté à Genspark. Connectez-vous pour utiliser Genspark pour les trois, ou renseignez vos propres fournisseurs ci-dessous.',
  notSetUp: 'Non configuré',
  needsSignIn: 'Se connecter à Genspark',
  needs: 'Non configuré : {blocks}',
  prefsTitle: 'Préférences du contrôle vocal',
  shortcut: 'Raccourci',
  shortcutHint:
    'Fait apparaître la fenêtre vocale depuis n’importe quelle application. Cliquez, puis appuyez sur les touches voulues.',
  shortcutPress: 'Appuyez sur les touches…',
  shortcutTaken: 'Une autre application utilise ce raccourci.',
  shortcutReset: 'Réinitialiser',
  pace: 'Rythme dans les autres applications',
  paceHint:
    'En mode lent, une pause précède chaque clic et chaque touche pour que vous puissiez suivre.',
  paceNormal: 'Normal',
  paceSlow: 'Lent',
  notes: 'À garder en tête',
  notesHint:
    'Suivi à chaque commande : comment vous appeler, la langue des réponses, vos applications préférées. Dites « retiens… » pour ajouter une ligne à la voix.',
} satisfies Record<keyof typeof zh, string>
