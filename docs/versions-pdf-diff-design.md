# Дизайн: live-diff буфера PDF (versions-pdf-diff)

**Статус:** РЕАЛИЗОВАН (2026-12-25), верификация: typecheck + юнит + e2e-регрессия; поведение при грязном буфере — ручной сценарий S12 (см. `docs/versioning-manual-test-scripts.md`)
**Задача:** GOAL.md № 19, четвёртая по приоритету (интервью раунд 4, 25.12.2026)

---

## 1. Проблема (известное ограничение)

Правки PDF живут в рендерере как pending-список до `save()`. Панельный Commit
работал через flush-save (сохранение на диск + коммит байтов), но **diff при
грязном буфере показывал состояние диска** — не то, что видит пользователь
(примечание в STATUS от 24.12.2026, «Известные ограничения»).

## 2. Решения из интервью (раунд 4, 2026-12-25)

| Вопрос | Решение |
|---|---|
| Точность | **Точный diff буфера**: материализация pending-правок в байты (через существующий конвейер сохранения), diff «буфер vs HEAD», без записи на диск документа |
| UX во время расчёта | **Существующие loading-паттерны** панели (модалка CHANGES с `loading`-пропом; блок превью со состоянием «Загрузка») — новых ключей i18n не потребовалось |
| Область | **Только diff с HEAD** (секция CHANGES и её модалка); превью «версия vs версия» читает стор и буфером не затрагивается; Commit работает как раньше (flush-save) |

## 3. Архитектура

Ключевая находка: shell `diffHead` в режиме `buffer` **уже потребляет
`live.bytes`** (извлекает текст через `extractText(bytes, format)` и считает
`contentChanged` через `documentsHaveSameContent`) — комментарий в коде
дословно: «an app that answers neither (pdf pending edits) falls back to
disk». Не хватало только ответа pdf-моста на `purpose='diff'`.

### 3.1 Новый IPC `pdf:build-for-diff` (pdf main)

- Авторизация как у `pdf:save`: `allowedByWc` + путь документа.
- **Redactions отклоняются** (`redactions are not previewed`): необратимые
  транзакции — не материал для превью; панель деградирует на disk-diff.
- Механика: полный конвейер сохранения **переиспользуется как есть** —
  `savePdfToPath(path, temp, request)` пишет в=temp-файл
  (`<os.tmpdir()>/genoffice-pdf-diff-<uuid>.pdf`), байты читаются, temp
  удаляется в `finally`. Диск документа не трогается вообще.
- Возврат: `{ ok, bytes }` / `{ ok, error }`.

### 3.2 Мост буфера (pdf renderer)

- `buildBufferBytes()`: зеркалирует сборку `save()` (`commitTextDraft`,
  `commitNoteEdit`, `editsPayload`, `formFieldsRef` — flushAll-эквивалент),
  но **не трогает** состояние сохранения, снапшоты и диск; вызывает
  `pdfApi.buildForDiff` и возвращает байты.
- Мост: `purpose === 'diff' && isDirty` → материализация →
  `versionsBufferReply(reqId, bytes, null, isDirty)`; при отказе —
  ответ с ошибкой (shell деградирует на disk-diff, как и раньше).
  Чистый буфер / stats — поведение прежнее (мгновенный ответ с dirty-флагом).
- Побочный эффект (осознанный, как у `save()`): клик по diff при открытом
  плавающем текстовом редакторе сворачивает черновик в pending-правки.

### 3.3 Shell

**Без изменений** — существующая ветка `live?.bytes` в `diffHead` покрывает
новый ответ (извлечение pdf-текста через `pdfToText`, `contentChanged` —
через `documentsHaveSameContent`).

## 4. Верификация

- typecheck `@genoffice/pdf` + `@genoffice/shell` — exit 0.
- Юнит pdf-workspace (pdf-crypt-real и прочие) — без изменений/зелёные.
- E2E-регрессия: `pdf-save-as-drops-old-versions`, батарея `versions-delete` /
  `versions-export` / `versions-preview` (pdf-кейсы панельных спеков) — новые
  ветки аддитивны (раньше `purpose='diff'` отвечал null → disk-fallback).
- **Новое поведение** (грязный буфер PDF → точный diff) в e2e не
  автоматизировано: pdf-редактирование — canvas-взаимодействие, существующие
  спеки его не автоматизируют (`edit: null` у pdf-кейсов). Ручной сценарий
  **S12** в `docs/versioning-manual-test-scripts.md`.

## 5. Вне области задачи

- Live-diff для других форматов — уже работает через буфер-мост (docs/
  markdown/html/sheets/slides/whiteboard отвечают текстом или байтами).
- Материализация redactions в превью — отклонено (необратимость).
- Кэш материализованных байт между повторными diff-кликами — не сделан
  (каждый клик = свежая материализация; простота и актуальность важнее).
