# Дизайн: push/pull + внешний git UI (versions-git-sync)

**Статус:** РЕАЛИЗОВАН (2026-12-25) — ядро `doc-versioning` (`d9aeaea`, suite 96/96) + shell-слой (IPC git-info/git-sync/git-open/git-copy-path + auth request/reply, инлайн auth-строка и git-секция панели, 13 i18n-ключей × 23 локали); typecheck doc-versioning/shell exit 0; e2e `versions-git-sync.spec.ts` 2/2 + регрессия delete/export/preview 3/3; реальный HTTPS push/pull — ручной сценарий S17 (сеть + auth не автоматизируются)
**Задача:** GOAL.md № 19, шестая (последняя) по приоритету

---

## 1. Решения из интервью (раунд 5, 2026-12-25)

| Вопрос         | Решение                                                                                                                                                                               |
| -------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Push-охват     | **Все ветки `genoffice/*`** внешнего репозитория — одна кнопка «полная синхронизация»                                                                                                 |
| Семантика pull | **Fetch в локальный внешний репозиторий**: remote-ветки зеркал видны через git-инструменты (SourceTree/VS Code), но НЕ в панели (стор версий локален; импорт в стор — отдельная фича) |
| Механика       | **isomorphic-git по HTTPS** (чистый JS, без системного git); авторизация при 401 — **диалог логин/токен** (кэш в памяти на сессию); нет remote → кнопка disabled + подсказка          |
| Внешний git UI | **«Открыть внешний репозиторий»** (`shell.openPath` — папка в проводнике) + **«Скопировать путь»** (буфер обмена) в шапке панели                                                      |

## 2. Контекст

- Зеркалирование (итерация 1–2): каждое сохранение коммитит в ветку
  `genoffice/<slug>-<hash>` ВНЕШНЕГО репозитория ( opt-in тумблер в панели).
  Зеркало — односторонняя запись: локальный стор версий
  (`%APPDATA%/GenOffice/doc-versions.git`) внешним git не является.
- `findExternalGitRepo(docPath)` + `getExternalMirrorInfo(docPath)` уже есть в
  `doc-versioning` (кэш предков при находке, BH-L).

## 3. Архитектура

### 3.1 `doc-versioning` — примитивы синхронизации

```typescript
/** remotes из .git/config внешнего репозитория (парсинг config, не изоморфный git) */
export async function listExternalRemotes(repoRoot: string): Promise<string[]>

/** ветки genoffice/* внешнего репозитория (git.listBranches + фильтр) */
export async function listMirrorBranches(repoRoot: string): Promise<string[]>

/**
 * Полная синхронизация: push всех genoffice/* в remote (non-force),
 * затем fetch origin, затем fast-forward локальных genoffice/* из
 * refs/remotes/<remote>/* когда локальная ветка — строгий предок remote
 * (расхождение/локальный впереди — пропуск с записью в diverged).
 */
export async function syncMirrorBranches(options: {
  repoRoot: string
  remote: string
  onAuth?: (url: string) => Promise<{ username: string; password: string } | null>
}): Promise<SyncResult>

interface SyncResult {
  ok: boolean
  pushed?: string[]
  pulled?: string[] // fast-forward'нутые
  diverged?: string[] // пропущены (расхождение или локальный впереди)
  error?: string
}
```

- **Push**: `git.push({ fs, gitdir: join(repoRoot, '.git'), remote, ref: 'refs/heads/<branch>', force: false, onAuth })` — по одной ветке; ошибка одной ветки не валит остальные (сводка в результате).
- **Fetch**: `git.fetch({ fs, gitdir, remote, onAuth })` — все ветки → `refs/remotes/<remote>/*`.
- **Fast-forward**: для каждой локальной `genoffice/*`: `isFastForward` (ancestor-check через `git.readCommit`/родительский обход) → `git.updateLocalReference` (force не нужен при ff). Дивергенция = пропуск + запись в `diverged` (без merge/rebase — чужие истории не склеиваем).
- onAuth-колбэк поднимается из main: сессия-кэш учёток `Map<remoteUrl, {username, password}>` в памяти процесса (на диск НЕ пишется).

### 3.2 Auth-ввод (уточнение реализации: инлайн-DOM в панели, не BrowserWindow)

Первоначальный набросок предполагал копию `promptPdfPassword` (отдельное
BrowserWindow + html). Уточнение по идиоме shell: **все текстовые вводные
паттерны оболочки — инлайн-DOM** (поле сообщения коммита, переименование
табов), а не модальные окна. Реализация:

- main→chrome: `shell:versions:git-auth-request` (`{ reqId, url }`) — вызывается
  из `onAuth`-колбэка transport'а (срабатывает на 401, не предсказуемо заранее);
- chrome→main: `shell:versions:git-auth-reply` (`{ reqId, username, password }`
  или `null` при отмене); main держит pending-promise по reqId, onAuth его
  резолвит; таймаут ожидания ответа (60 с) → отмена;
- панель: при auth-request показывается инлайн-строка (username + token/password
  поля + OK/Отмена) в git-секции; отправка → reply;
- кэш учёток: `Map<remoteUrl, {username, password}>` в памяти main на сессию
  (на диск НЕ пишется — безопасность); повторные sync без нового промпта.

### 3.3 IPC (`apps/shell`)

| Канал                          | Смысл                                                                                                                          |
| ------------------------------ | ------------------------------------------------------------------------------------------------------------------------------ |
| `shell:versions:git-info`      | `{ repoRoot?, branch?, remotes, mirrorBranches, mirrorEnabled }` для активного документа (auth: chrome-trust + tab allow-list) |
| `shell:versions:git-sync`      | `{ ok, pushed, pulled, diverged, error? }` — push всех + fetch + ff                                                            |
| `shell:versions:git-open`      | `shell.openPath(repoRoot)`                                                                                                     |
| `shell:versions:git-copy-path` | `clipboard.writeText(repoRoot)`                                                                                                |

### 3.4 Панель (`VersionsPanel.tsx`)

- Строка `sv-git-row` под путём документа — **только когда внешний репозиторий
  найден** (иначе строки нет вовсе): три компактные кнопки с тултипами:
  - ⟳ «Синхронизировать с remote» (`versionsGitSync`) — disabled при отсутствии
    remote (тултип «remote не настроен» `versionsGitNoRemote`); спиннер во
    время операции; результат — notice: «Синхронизировано: N pushed, M pulled»
    (`versionsGitSyncDone`, параметры {pushed}/{pulled} — без падежей) или
    «N веток с расхождением — пропущены» (`versionsGitDiverged`) при diverged;
  - «Открыть внешний репозиторий» (`versionsGitOpenRepo`) — openPath;
  - «Скопировать путь» (`versionsGitCopyPath`) — clipboard + notice
    «Путь скопирован» (`versionsGitCopied`).
- git-info кешируется на документ (обновление при открытии панели и после
  переключения таба — существующий path-effect).

### 3.5 i18n

7 ключей × 23 локали: `versionsGitSync`, `versionsGitNoRemote`,
`versionsGitSyncDone`, `versionsGitDiverged`, `versionsGitSyncFailed`,
`versionsGitOpenRepo`, `versionsGitCopyPath`, `versionsGitCopied` — 8 ключей
(синхронизация: заголовок промпта auth — `versionsGitAuthTitle`).

## 4. Тесты

- **Unit (`doc-versioning`, новый `git-sync.test.ts`):** парсинг `.git/config`
  (remotes); фильтрация `genoffice/*`; синхронизация на ЛОКАЛЬНОМ bare-репо
  (file-remote): push создаёт ветки на bare, fetch+ff подтягивает чужие
  коммиты, дивергенция → пропуск с записью в diverged, ошибка одной ветки не
  валит остальные. (Если isomorphic-git не тянет file-remote push — mock-уровень
  для push/fetch + реальные тесты только на config/branch-list/ff-логику.)
- **E2E (`versions-git-sync.spec.ts`):** документ ВНЕ внешнего репозитория →
  git-строка отсутствует; документ ВНУТРИ temp-репозитория без remote →
  строка есть, «Синхронизировать» disabled; «Скопировать путь» → буфер
  содержит путь (clipboard через app.evaluate).
- **Ручной сценарий S17:** реальный push/pull в GitHub/GitLab-репозиторий
  (auth-диалог, токен, diverged-ветка, вторая машина) — автоматизации не
  поддаётся (сеть + auth).

## 5. Вне области задачи

- Импорт версий из внешнего репозитория в локальный стор (панель между
  машинами) — отдельная фича, решается отдельно.
- Персистентное хранение git-учётных данных (keychain) — только сессионный
  кэш; безопасность важнее удобства v1.
- Prune удалённых веток при fetch, теги, LFS,force-push, merge/rebase
  дивергированных веток.
- Настройка внешней git-программы (SourceTree/VS Code по команде) —
  openPath + копирование пути покрывают «открыть чем угодно» через проводник.
