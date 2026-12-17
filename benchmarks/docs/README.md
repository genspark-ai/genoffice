# Docs performance v1

The fixture and measurement contract are the permanent reference for the Docs
performance suite. The command lists all eleven scenarios and their subcases.
Available means executable, not that a case has passed on the current build.

- `fixture-v1.docx` is the only input DOCX. Every sentence, label and image is
  fictional. The generator takes no source documents, images, templates or
  network input. The package contains no personal author metadata, external
  relationships, attachments or embedded original files.
- `fixture-v1.manifest.json` pins the input bytes, body text, landmarks, media
  and structural counts. The package uses a fixed entry order, timestamp and
  uncompressed ZIP entries for byte-identical generation across compressors.
- `protocol-v1.json` fixes the journeys, start and end conditions, correctness
  checks and sample counts. It does not define separate tests by host or OS.
  Changing build or host cannot change a scenario or its success criterion.

The fixture has a plain opening, a cross-page table with merged cells and a
long row, dense tables, repeated and distinct procedurally generated images,
mixed paper geometry, running headers and footers, and landmarks for editing
and moving across distant or authored page breaks. It omits structures known
to force a different default rendering path before the benchmark even starts.
It does not represent small-document opening behavior or reproduce any private
document. Anchors and semantics are fixed. A page count is not pinned across
environments.

Verify the frozen inputs without rewriting them:

```sh
python3 -I benchmarks/docs/generate_fixture.py --check
python3 -B -m unittest discover -s benchmarks/docs -p 'test_fixture_v1.py'
```

To reproduce the artifacts away from the checkout:

```sh
python3 -I benchmarks/docs/generate_fixture.py --out /path/to/empty/output
```

Do not replace a frozen fixture, change timing endpoints or remove scenarios
to make a candidate pass. An intentional change requires a separate protocol
or fixture version and an overlap comparison. Use copies for edit, save and
export. Keep raw run evidence outside the tracked fixture directory.

## Functional acceptance for layout changes

Run the functional regression suites on the reference revision and the
candidate before using the timing results for acceptance. Use the same
document fixtures, actions and assertions for both runs.

Build each revision with `npm run build:all` and `npm run build:sdk`, then run:

```sh
npm run test:e2e -- e2e/docs-*.spec.ts
npm run test:sdk:browser
npm run test:sdk:electron
```

- Run `npm run test:e2e -- e2e/docs-truths.spec.ts` on macOS. The Linux
  workflow skips these font-dependent rendered Word fixtures. Record pass,
  failure and skip counts by suite and platform. A required case that did
  not execute, or could not read the actual layout, blocks acceptance.
- Cover the desktop editor, the supported SDK hosts and the MCP operations
  affected by the change. Use the [Qt integration tests](../../apps/docs/sdk/README.md#qt-integration)
  for the native Qt host. Exercise the native body and paginated body when both
  can handle the document. Assert that the intended editing path is active in
  each test before performing the action.
- Test each affected editing action on the opening page and after scrolling.
  Assert the target object, destination, viewport and saved document where
  the action changes them. The opened-document suite runs in desktop CI on
  Windows and Linux and exercises multi-page navigation, typing at the
  document end, search during opening and picture wrapping. Run the same
  suite on macOS for changes to document presentation:

  ```sh
  npm run test:e2e -- e2e/docs-opened-document-functionality.spec.ts
  ```

- Use the authoritative document for text, selection and mutations, and a
  published layout for page and viewport queries. Exercise the transition
  from staged opening to complete content and any transition between
  editing presentations. Confirm that navigation works when the destination
  page is off screen and that the next edit reaches the intended position.
- For each defect found in a real document, reproduce the interaction with a
  fictional fixture and add it to the existing end-to-end suites. Run the
  case against the affected revision to verify that it detects the defect.
- Keep the full desktop and SDK regression results with the performance
  comparison. A failing functional assertion blocks acceptance.

## Run the reference benchmark

From the repository root, with dependencies installed and Playwright Chromium
available:

```sh
npm run build:embedded -w @genoffice/docs
npm run bench:docs -- --list
npm run bench:docs -- --baseline apps/docs/out/embedded --scenario open.fresh
```

Without `--candidate`, both labels use the same bundle (A/A). For A/B, build
each revision in a separate checkout and pass the two `apps/docs/out/embedded`
directories:

```sh
npm run bench:docs -- \
  --baseline /path/to/baseline/apps/docs/out/embedded \
  --candidate /path/to/candidate/apps/docs/out/embedded \
  --scenario open.fresh
```

The runner serves those production SDK files and the frozen DOCX over loopback.
It does not build or switch branches, read other documents, or change which
implementation handles the fixture. Only one trial runs at a time.
Each successive pair reverses the execution order. The standard comparison
runs three attempts per build for each of the 16 cases (96 attempts total).
Failed and unavailable attempts count toward the three and retain their
evidence. Start with a matching A/A run. An explicit `--samples` override is
for diagnostics and does not change the standard.

Run a scenario with `--scenario edit.body` or isolate a listed subcase with
`--case edit.body:middle`. Body edits are reported separately at the start,
middle and tail. Continuous scroll has two start anchors. Table typing, cell
selection and resizing each get their own fresh open, samples and metrics.
With the caret in the first cell, the drag starts on the adjacent visible cell
with Shift to establish a cell selection. Then the real viewport is moved
under the held pointer to reveal the last cell. The resize drag uses a fixed 32 CSS px displacement.
Both actions must pass the full model and rendered-destination checks.

Fresh means a new browser context and editor instance. It does not mean cleared
OS caches or a newly launched Chromium process. Reopen uses a warmed instance,
switches to a blank document, and requires a new document token on opening. The
reference is headless Chromium at 1500×1000 CSS px and 1× device scale, en-US,
light theme, with external requests blocked. Use the same machine and runtime
for both builds. No cross-machine timing comparison is implied.

The open case records the SDK result, the first hit-testable title, the first
complete semantic body (verified against the exact body-text hash), and observed
layout stability. For the native route, settlement requires a layout
publication for the current source document. For the model viewport it
requires the busy state to clear for that source. Both also require a numeric
page count, loaded fonts, and an unchanged geometry probe for 1.8 seconds.
Scroll-to-end is a single scroll offset change on the actual editor viewport,
not a Find action, an OS drag latency measurement, or a retry. The runner checks
the resulting last rendered page with the tail landmark even if the marker's
glyphs are above the viewport at the very bottom. After edit, the jump dispatches
in the frame that confirms the edit. Arrival and edited-layout settlement are
recorded separately.

For the pending-layout edit, the current document must still have outstanding
layout work at trusted key dispatch. The reference records whether the native
body was still streaming, native pagination was pending, or the model
viewport was busy.
The runner verifies the trusted click hit the target paragraph, then places
the caret at the protocol’s exact offset via the same SDK setup used for body
edits. The click caret is kept as diagnostic evidence, not a timed endpoint.
A missing observable window is reported separately, with no timing sample.
Continuous scroll sends the prescribed trusted wheel events and records their
actual driver dispatch and renderer arrival cadence, frame gaps and Long Tasks
API durations. Coalesced wheel events are recorded, but the total trusted
wheel delta must still match the prescribed input. A
zero longest task means the API reported no task over its reporting threshold,
not that the main thread did no work.

The Browser SDK output host writes a trial's DOCX to scratch storage, parses
those bytes independently, checks the exact persisted edit and content plus
unchanged image bytes, and reopens them in a separate editor context. PDF uses
the editor's real export and preview path with Chromium's print backend. The
runner checks the merged PDF's page count, ordered page sizes, text landmarks,
unsaved edit and expected image pages. It does not report physical printer
latency, and no user file or fixture is overwritten.

Results go to a new directory under `test-results/docs-perf/` by default, or use
`--out <new-directory>`. Keep `metadata.json`, `samples.jsonl`, and
`summary.json` together. The run exits with a failure code if any sample
fails. The summary includes observed minimum, median and maximum,
valid/failed/missing counts, and paired differences. Three attempts do not
establish a tail percentile. A/A shows observed variation, not a universal cutoff.
A/B alone never declares a performance win or regression.

```sh
node --test benchmarks/docs/*.test.mjs
```

## Drag interaction checks

### Column resize scaling

The scaling protocol repeats the v1 cross-page column resize with the original
fixture and four pinned fictional derivatives. The long variant appends prose
after the original content. The late variant puts the same fictional prose
before the measured table in a separate section. The single-section variant puts
the same prose before the table and applies the cover paper throughout. The rows
variant adds rows after the measured cell in the same target table. All preserve
the measured cell and the pointer gesture. The same production runner records
three pairs per variant. It measures the time from release to the first animation frame where the target cell has
its final horizontal position and width (`tableWidthVisible`), and the time
until the edited revision settles (`tableResize`). The frame observation starts
in the trusted release event and checks that the model records the wider grid.
When the build reports its pagination work, each sample also records the
recomputed, reused, retained prefix and transmitted page counts. Use these counts alongside
the timings to check how much work the additional pages require.

```sh
for scale in base long late single-section rows; do
  npm run bench:docs -- --baseline /path/to/baseline/embedded \
    --candidate /path/to/candidate/embedded --resize-scale "$scale"
done
```

Keep the five summaries together. Compare the resize latency difference
between variants within a build, then compare that difference across builds.
The generated inputs and their hashes are fixed in `resize-scale-v1.json`.
The standard v1 comparison continues to use the frozen original fixture.

The table `selection` and `resize` cases above use the frozen `fixture-v1.docx`.
The SDK suite also exercises short synthetic documents that isolate the actual
pointer gestures for tables, pictures and shapes. It checks cancellation,
drop geometry, persisted edits, and selected cross-page and scroll paths.
Use the same cases and three repetitions for each build.

```sh
FORAOFFICE_DRAG_MEASURE=1 FORAOFFICE_DRAG_SDK_DIR=/path/to/embedded \
  npx playwright test --config e2e/playwright.config.ts e2e/docs-sdk-safe-editing.spec.ts \
  --grep 'drag matrix:|table (column|row|corner) resize previews|floating table uses|an in-flow table moves|cross-page picture drag|picture drag with wheel|mouse and MCP position' \
  --repeat-each=3 --reporter=json
```

Run without `FORAOFFICE_DRAG_MEASURE` with `FORAOFFICE_SDK_TEST_HOST=electron`
to exercise the same functional checks in an Electron host. Chromium CDP
attachments record layout count, style recalculation count, layout CPU
time and task CPU time over 24 pointer moves with one animation frame per
move. Release checks observe the table or picture in subsequent frames or
inspect the saved and reopened document. Keep per-case samples and ranges
when comparing builds.
