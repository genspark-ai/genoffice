# core-wasm

Byte-level cores of several packages, written in Rust and run as WebAssembly,
one module per cargo feature (`zip`, `ole`, `nodezlib`, `hash`, `markup`,
`ppt`, `pdf`, `jpeg`; sections below). Each was kept only where it measured at least
as fast as the TypeScript it replaces and gave identical results; the old
code stays in each package's `tests/reference-*.ts` for the differential
tests. `jpeg` replaced no TypeScript: it is new work.

| Module                    | Used by                    | What it does                                                                                                                                                                                               |
| ------------------------- | -------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `zip` (`rust/src/zip.rs`) | `@genoffice/zip-gate`      | Reads a zip's central directory and inflates every part, refusing one byte past what each part declares (the zip-bomb gate), with zlib (via `zlib-rs`), the inflater browsers' `DecompressionStream` uses. |
| `ole` (`rust/src/ole.rs`) | `@genoffice/compound-file` | Reads OLE2 compound files (`.doc`, `.ppt`, embedded objects), a port of the `cfb` package's reader, and writes and reads OLE Package objects.                                                              |

The TypeScript APIs of both packages are unchanged; `src/zip.ts` and
`src/ole.ts` are the bridges they call.

Two more serve the browser's stand-ins for Node built-ins
(`packages/host/src/node-shims`), whose APIs are Node's:

- `nodezlib` (`rust/src/nodezlib.rs`, bridge `src/nodezlib.ts`): `inflateSync`,
  `inflateRawSync`, `gunzipSync` and `unzipSync` on `zlib-rs`, run the way
  Node's sync calls run zlib (16 KiB output steps, `Z_FINISH`, gzip members,
  `maxOutputLength`), so streams are accepted and refused with Node's
  messages, codes and errnos, checksums included. Where it refuses a stream
  the shim's earlier fflate inflate (which skipped checksums and trailers)
  still runs, so nothing that inflated before stops inflating. Deflate and
  crc32 stay on fflate and a table loop: in wasm they were slower on the
  small inputs they get, or no faster.
- `hash` (`rust/src/hash.rs`, bridge `src/hash.ts`): `createHash` for md5,
  sha1 and sha2 on the RustCrypto crates, used for hashes whose first update
  is 32 KiB or more; smaller ones stay on `@noble/hashes`, which is as fast
  there once making an instance is counted.

## Behaviour

The rewrite keeps every answer the TypeScript and `cfb` code gave, and the
differential tests check it:

- `packages/zip-gate/tests/differential.test.ts` runs the old gate
  (`reference-gate.ts`, kept verbatim) and the new one over real packages and
  hundreds of damaged copies: same parts, same refusals, same messages.
- `packages/compound-file/tests/differential.test.ts` does the same against
  `cfb` (run in a VM context with a time limit, `sandboxed-cfb.ts`), over
  legacy files and Package objects and their damaged copies.
- `packages/host/tests/zlib-differential.test.ts` and
  `crypto-differential.test.ts` run the shims against Node's own `zlib` and
  `crypto` over every deflated part of the repo's Office packages and
  damaged copies of them: same bytes or the same error, except that wherever
  the fflate shim it replaced returned data (`reference-zlib.ts`, kept
  verbatim; it skipped checksums and trailers) the shim still returns that
  data. The noble shim is kept as `reference-crypto.ts`.

Differences, all on hostile input: where `cfb` never returns (a sector chain
that loops, a directory tree that loops) or overflows its stack (a DIFAT
chain thousands of sectors long), the wasm reader stops and reports the file
as corrupt. A refusal's own reason is worded here, not by `cfb`.

## Building

The modules are committed, base64-encoded, in `src/*.generated.ts`, so the
app builds need no Rust toolchain. After changing anything under `rust/`:

```bash
rustup target add wasm32-unknown-unknown
npm run build:core-wasm            # or name modules: node packages/core-wasm/scripts/build.mjs ppt
cargo test --manifest-path packages/core-wasm/rust/Cargo.toml --no-default-features --features ppt
```

(`cargo test` alone covers only the default features, `zip` and `ole`; CI
tests each module's feature in turn.)

The script checks that each module imports nothing. On wasm the crate is
`no_std`, with a bump allocator (`rust/src/heap.rs`): each operation gets a
fresh instance, so its memory goes when the operation ends, and leaving out
std's allocator and panic formatting keeps the modules small.

## Runtime

Each module is compiled once per page or worker (synchronously: V8 compiles
wasm functions lazily, so this costs a millisecond or two) and instantiated
per operation. The pages' CSP already allows wasm (`'wasm-unsafe-eval'`).

The exception is `nodezlib`, whose calls are many and mostly small (a median
package part inflates to about half a kilobyte, and an instance costs more
than that): one instance serves call after call until its memory passes
4 MiB or a call traps, and the next call starts a fresh one.

## markup

`markup` (`rust/src/markup/`, bridge `src/markup.ts`) reads the packages of
`@genoffice/hwp2docx` and `@genoffice/odf2ooxml`:

- `MarkupPackage` opens a zip as `JSZip.loadAsync` 3.10 opens it (the same
  refusals, names, folders and `files` key order), and a part reads as
  JSZip's stream delivers it: pako's 16 KiB output chunks, so a part that
  fails to inflate keeps the whole chunks before the failure, and JSZip's
  "uncompressed data size mismatch" error. The one difference: a zip64 end
  record whose extensible data JSZip reads forever is refused instead.
- `parseMarkup` / `parseMarkupBytes` build fast-xml-parser 5's
  `preserveOrder` tree with the options both packages use (entities, CR
  normalisation, attribute matching, CDATA, comments, reserved and renamed
  names, the nesting limit), or return null where fast-xml-parser must answer
  itself (a DOCTYPE, input it throws on, a wasm trap); the callers then run
  it, so every input gets the tree or `null` it got before.

The ODF reader also waits as many microtask turns per picture as JSZip took
to deliver it, so pictures read side by side are still placed in the order
they finished. `packages/odf2ooxml/tests/markup-differential.test.ts` and
`packages/hwp2docx/tests/markup-differential.test.ts` compare all of it with
the code it replaced (`reference-*.ts`, kept verbatim) on real documents,
damaged copies and generated malformed XML. The conversion walkers, unit
conversions and BMP → PNG (whose fflate deflate output is part of the .docx
bytes) stay in TypeScript. Its Rust tests need the feature:
`cargo test --manifest-path packages/core-wasm/rust/Cargo.toml --no-default-features --features markup`.

## ppt

`ppt` (`rust/src/ppt/`, bridge `src/ppt.ts`) is the legacy PowerPoint
reader and .pptx writer of `@genoffice/ppt2pptx`: `convertPptToPptx` and
`parsePptPresentation` hand it the streams the shared OLE2 opener
(`@genoffice/compound-file`) found, and it walks the change directory,
masters, text styles, Escher drawings and pictures (fflate's inflate, quirks
included, for metafile blips and metroBlob packages), writes every part as
the TypeScript did and zips them in JSZip's order with its folder entries.
Parts are deflated with `zlib-rs` (level 7, the lazy matcher pako's level 6
uses), so the container bytes differ from JSZip's but every part unzips to
the same bytes. `parsePptPresentation` gets the model back as JSON and its
pictures decode on demand. What the TypeScript took from the host stays
there: the field-id counter that runs across conversions, the date of a
date field, the zip timestamps, and how JSZip encoded lone surrogates
(U+FFFD where a `Buffer` exists, the surrogate's own bytes otherwise). So
do `Math.sin` and `Math.cos`: V8's come from glibc and round differently
from `libm`'s now and then, so a run that turns shapes answers with the
angles it needs and runs again with the engine's values (`atan2`, which V8
takes from fdlibm, matches `libm` bit for bit).

`packages/ppt2pptx/tests/differential.test.ts` compares parts, warnings,
errors and the model with the code it replaced (`reference-*.ts`, kept
verbatim) on the real fixture, synthetic decks and seeded damaged copies.
The one difference: the TypeScript recursed through chains of title masters
and nested ProgTags until V8's stack ran out (between about 3,700 and 8,000
levels, depending on the engine and how warm the code was); the core walks
them iteratively and throws the same `RangeError` past a fixed 6,000.
Its Rust tests need the feature:
`cargo test --manifest-path packages/core-wasm/rust/Cargo.toml --no-default-features --features ppt`.

## pdf

`pdf` (`rust/src/pdf/`, bridge `src/pdf.ts`) runs the text path of
`@genoffice/pdf2docx`'s layout analysis: `dedupeDoubleDrawnChars` +
`calibrateFontSizes` over a page's chars, and `groupIntoLines` /
`groupIntoWords` / `buildSpans` (`analyzeChars`) and `splitIntoUnits`. Chars
cross as f64 records with their strings interned by the caller
(`packages/pdf2docx/src/analyze/text-core.ts`); answers name chars by index,
and the caller rebuilds the same objects, shared boxes and property order.
Every number follows JavaScript's semantics (`Math.min`/`max` with NaN and
-0, V8's `Math.hypot`, `toFixed(1)` and its `Number()` round trip, stable
sorts), checked against V8-written vectors when `PDF_JS_VECTORS` names a file.

The TypeScript stays and still runs for right-to-left text and Arabic
presentation forms (`normalizeArabicForms` / bidi-js), combining-mark
clustering, input with a NaN or a font size past 9e14 (the core declines),
calls under 16–32 chars or over 100,000 (slower in wasm), and a trap. Like
`nodezlib`, one instance serves many calls (a page makes dozens): each call
first releases what the previous one allocated, and an instance past 32 MiB
is dropped. Compiling costs about 8 ms in Chromium, more than a small
document saves, so a document compiles the module only when it carries at
least 5,000 chars; lighter ones use it once compiled.
`packages/pdf2docx/tests/text-core.test.ts` compares the layout model
(property order, -0, sharing) and the .docx / .pptx / .xlsx parts with the
TypeScript on every fixture and on seeded damaged pages. Its Rust tests need
the feature:
`cargo test --manifest-path packages/core-wasm/rust/Cargo.toml --no-default-features --features pdf`.

## jpeg

`jpeg` (`rust/src/jpeg.rs`, bridge `src/jpeg.ts`) is a baseline JPEG
encoder (ITU T.81 with the tables of its Annex K: YCbCr 4:2:0, or one
component for grey pixels; the AAN DCT; the standard Huffman tables).
`@genoffice/pdf2docx` encodes each opaque raster it makes (a page's painted
background, a re-rendered or flattened photo, a vector region) both as PNG
and with this, and keeps the JPEG when it is at most half the PNG
(`packages/pdf2docx/src/extract/raster.ts`): photographic pages shrink
several times, while flat artwork stays a lossless PNG. At quality 85 its
files match Pillow's (libjpeg) in size and fidelity. Without WebAssembly the
caller keeps the PNG. Tests:
`cargo test --manifest-path packages/core-wasm/rust/Cargo.toml --no-default-features --features jpeg`
and `packages/pdf2docx/tests/raster.test.ts`.
