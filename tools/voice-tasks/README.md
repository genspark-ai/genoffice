# Voice control on a real desktop

Twelve spoken-style commands carried out by the built app with the live model, in
real applications (TextEdit, Calculator, Finder, Safari, GenOffice), each checked
from what it left behind: a file, a form a local page received, the document.

It takes over the mouse and the keyboard, so it only starts when asked to:

```
npm run build -w @genoffice/shell
VOICE_TASKS_GO=1 npx playwright test --config tools/voice-tasks/playwright.config.ts
```

macOS only. The terminal needs Accessibility and Screen Recording, and GenOffice
has to be signed in. Files live in a scratch folder. `VOICE_TASKS_OUT` names the
file the results are appended to, one JSON line per task: whether it was done,
what was replied, the steps, the rounds and the time. A reply that claims more
than was done is read off those lines.

`VOICE_TASKS_SET=hard` runs eight longer ones instead: two or three applications,
more than five steps, or the same thing done to several files or fields.

`checks.spec.ts` tries the checks themselves and touches no application.
