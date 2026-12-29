# Modelli IA e impostazioni

## Provider e modelli

Modelli e chiavi si configurano nelle impostazioni (la riga dell'account in basso a sinistra in Home):

![La finestra Impostazioni](img/settings-general.png)

- **Genspark ospitato**: effettua l'accesso (flusso con codice dispositivo) e usalo — nessuna configurazione richiesta.
- **Endpoint personalizzati (BYOK)**: Impostazioni ▸ IA accetta un URL di base e una chiave API per ogni protocollo — compatibile con OpenAI, Anthropic, Gemini, DeepSeek, DashScope (qwen) e altro. Le chiavi sono memorizzate nel file delle impostazioni dell'app su questa macchina e inviate solo nelle intestazioni delle richieste. Atlas Cloud figura tra i protocolli integrati.
- Puoi scegliere un modello diverso per ciascuna capacità: chat/generazione, generazione di immagini, analisi delle immagini.
- **MiniMax H3-Image** e **MiniMax H3-Image Highspeed** sono disponibili per generare immagini accanto a image-01 (fino a 16 immagini di riferimento per la modifica).
- **Sforzo di ragionamento e nuovi modelli**: sforzo di ragionamento configurabile per modello (incluso DeepSeek) e protocollo OpenAI Responses per gli endpoint personalizzati; provider come MiniMax, SiliconFlow, PPIO, Stability AI, FLUX e SearchApi, con modelli tra cui Hy4, Ling 3.x e Kimi K3.1 Pro.
- **Prova connessione**: verifica che l'endpoint sia raggiungibile e che il modello sia visibile prima di salvare.
- Gli URL di base possono contenere un percorso e una stringa di query (stile gateway); i percorsi degli endpoint vengono aggiunti correttamente.

## Integrazione con la CLI (classe Codex)

- Le impostazioni accettano il percorso di un programma CLI locale (le directory home non ASCII e il prefisso ~ funzionano; ~ viene espanso automaticamente); Rileva modelli interroga la CLI sui modelli disponibili.
- La convalida verifica solo l'esistenza — nessuna restrizione sul set di caratteri.

## Quando hanno effetto le modifiche

- Le modifiche a modello ed endpoint hanno effetto immediato; una conversazione in corso mantiene la vecchia configurazione fino al turno successivo.
