# KI-Modelle und Einstellungen

## Anbieter und Modelle

Modelle und Schlüssel werden in den Einstellungen konfiguriert (die Kontenzeile unten links auf der Startseite):

![Das Einstellungsfenster](img/settings-general.png)

- **Genspark gehostet**: anmelden (Gerätecode-Verfahren) und loslegen — ganz ohne Konfiguration.
- **Eigene Endpunkte (BYOK)**: Einstellungen ▸ KI erwartet eine Basis-URL und einen API-Schlüssel pro Protokoll — OpenAI-kompatibel, Anthropic, Gemini, DeepSeek, DashScope (qwen) und mehr. Schlüssel werden in der Einstellungsdatei der App auf diesem Rechner gespeichert und nur in den Anfrage-Headern gesendet. Atlas Cloud gehört zu den eingebauten Protokollen.
- Je nach Fähigkeit lässt sich ein anderes Modell wählen: Chat/Erzeugung, Bilderzeugung, Bildanalyse.
- **MiniMax H3-Image** und **MiniMax H3-Image Highspeed** stehen neben image-01 für die Bilderzeugung bereit (bis zu 16 Referenzbilder pro Bearbeitung).
- **Denkaufwand & neue Modelle**: modellbezogener Begründungsaufwand (einschließlich DeepSeek) und das OpenAI-Responses-Protokoll für eigene Endpunkte; Anbieter wie MiniMax, SiliconFlow, PPIO, Stability AI, FLUX und SearchApi, mit Modellen wie Hy4, Ling 3.x und Kimi K3.1 Pro.
- **Verbindung testen**: prüft die Erreichbarkeit des Endpunkts und die Sichtbarkeit des Modells, bevor gespeichert wird.
- Basis-URLs dürfen Pfad und Abfragezeichenfolge enthalten (Gateway-Stil); Endpunktpfade werden korrekt angehängt.

## CLI-Integration (Codex-Klasse)

- Die Einstellungen nehmen einen Pfad zu einem lokalen CLI-Programm auf (Heimatverzeichnisse mit Nicht-ASCII-Zeichen und ein ~-Präfix funktionieren; ~ wird automatisch aufgelöst); Modelle erkennen tastet die verfügbaren Modelle der CLI ab.
- Die Prüfung kontrolliert nur die Existenz — keine Einschränkung des Zeichensatzes.

## Wann Änderungen wirksam werden

- Änderungen an Modell und Endpunkt gelten sofort; eine laufende Unterhaltung behält die alte Konfiguration bis zu ihrem nächsten Durchgang.
