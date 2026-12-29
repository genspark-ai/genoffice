# Дизайн: экспорт истории версий (versions-export)

**Статус:** РЕАЛИЗОВАНО И ВЕРИФИЦИРОВАНО (2026-12-25) — unit 88/88 doc-versioning (2 новых в `export.test.ts`), e2e `versions-export.spec.ts` 1/1, typecheck shell/doc-versioning exit 0, i18n 4 ключа × 23 локали. Отклонение от дизайна: `versionsExportDone` без `{n}` (в русском три падежные формы числа «версий/версии/версия» — упрощение ради корректности 23 локалей)
**Задача:** GOAL.md № 19, вторая по приоритету (интервью 25.12.2026: zip+manifest / вся история / кнопка в панели)

---

## 1. Решения из интервью

| Вопрос      | Решение                                                                                  |
| ----------- | ---------------------------------------------------------------------------------------- |
| Формат      | **Zip + `manifest.json`**: по файлу на версию, именованию с датой и oid                  |
| Объём       | **Вся история** документа из хранилища (весь timeline, включая base)                     |
| Точка входа | **Кнопка в шапке панели версий** (рядом с тумблером зеркала) → системный «Сохранить как» |

## 2. Архитектура

### 2.1 Пакет `doc-versioning` — `exportHistory`

```typescript
// packages/doc-versioning/src/index.ts
export async function exportHistory(
  options: EnsureRepoOptions & { zipPath: string },
): Promise<{ ok: boolean; versions?: number; error?: string }>
```

- Под `withRepoLock` (согласованность с коммитами/prune).
- Состав: `listVersions` (весь timeline) + `readVersion` для каждой oid.
- Имена файлов: `<yyyy-MM-dd HH-mm-ss>_<short-oid>.<ext>` по timestamp коммита;
  sanitization запрещённых для ФС символов; коллизии — суффикс `-2`, `-3`…
- `manifest.json`: `{ document: <path>, exportedAt: <ISO>, format: 'genoffice-versions-v1',
versions: [{ oid, shortOid, ts, source, sizeBytes, message, file }] }` —
  `file` = имя файла версии в zip (для программного сопоставления).
- Zip-запись: `jszip` (уже в monorepo через docx-engine) — новая зависимость
  пакета `doc-versioning` (dev→prod: jszip в dependencies).
- Пустая история (нет ветки) → `{ ok: false, error: 'no-history' }`.
- Недостижимая версия (readVersion → null, гонка с gc) → пропуск с записью в
  manifest `errors: [...]`, остальные выгружаются.

### 2.2 IPC (`apps/shell`)

- Канал `shell:versions:export` в `versions-api.ts`; авторизация как у `restore`
  (chrome-trust либо wc-id владеющего view + tab allow-list).
- Main-хендлер: если путь не передан — `dialog.showSaveDialog` (фильтр
  «Архив zip», имя по умолчанию `<basename>-history-<yyyy-MM-dd>.zip`);
  отмена диалога → `{ ok: false, canceled: true }` (без ошибки).
- Затем `exportHistory(userDataDir, docPath, zipPath)` → ответ `{ ok, versions?, canceled?, error? }`.
- Опциональный параметр `zipPath` в IPC — для e2e (диалог не показывать).

### 2.3 Панель (`VersionsPanel.tsx`)

- Кнопка «Экспорт истории» (иконка+текст или иконка) в шапке панели рядом с
  тумблером зеркала; disabled при пустом timeline.
- Спиннер на кнопке во время экспорта; после успеха — инлайн-уведомление
  «История экспортирована (N версий)»; при ошибке/отмене — тихий выход
  (отмена диалога) либо инлайн-ошибка (сбой записи).

### 2.4 i18n

Ключи ×23: `versionsExport`, `versionsExportDone`, `versionsExportFailed`,
`versionsExportNoHistory`. Перевод: ru/en вручную, остальные 21 — по образцу
существующих versions-ключей; i18n-тесты ×23 обязательны.

## 3. Тесты

- **Unit (`doc-versioning`):** структура zip (имена файлов, manifest-поля,
  соответствие oid↔file); sanitization имён; коллизии; `no-history`;
  пропуск недоступной версии с записью в `errors`.
- **E2E:** кнопка в панели → экспорт по явному пути (без диалога) →
  архив валиден, manifest содержит все версии timeline.
- **i18n:** 27/27.

## 4. Вне области задачи

- Выборочный диапазон/чекбоксы версий (отклонено интервью).
- Инкрементальный экспорт, 7z, шифрование архива — не запрашивались.
- Восстановление из экспорта (импортование) — отдельная задача при запросе.
