# Metric-compatible fallback fonts

Source: fonts bundled with LibreOffice (`/Applications/LibreOffice.app/Contents/Resources/fonts/truetype`),
freely redistributable with the app. Licenses: Carlito and Liberation are
**SIL Open Font License 1.1** (see `LICENSE-OFL.txt`); Caladea is
**Apache License 2.0** (copyright Huerta Tipografica).

| Font                 | License    | Metric-compatible Word counterpart        |
| -------------------- | ---------- | ----------------------------------------- |
| Carlito GO           | OFL 1.1    | Calibri (Word's default body font)        |
| Caladea              | Apache-2.0 | Cambria                                   |
| Cambria Math GO      | Apache-2.0 | Cambria Math (Caladea, adjusted)          |
| Liberation Serif     | OFL 1.1    | Times New Roman                           |
| Liberation Sans      | OFL 1.1    | Arial                                     |
| Liberation Mono      | OFL 1.1    | Courier New                               |
| Aptos GO             | OFL 1.1    | Aptos (Carlito, advance-matched)          |
| Aptos Display GO     | OFL 1.1    | Aptos Display (Carlito, advance-matched)  |
| Aptos Narrow GO      | OFL 1.1    | Aptos Narrow (Carlito, adv.-matched)      |
| Bookman Old Style GO | Apache-2.0 | Bookman Old Style (Caladea, adv.-matched) |
| Century Gothic GO    | OFL 1.1    | Century Gothic (Liberation Sans, adv.-m.) |

"Carlito GO" (`Carlito-*.ttf`) is a derivative of Carlito 1.103: a build-time patch
(`tools/patch-carlito-vi.py`) rebuilds Vietnamese precomposed glyphs whose above mark
(circumflex/breve) was dropped (Ậ/Ệ/Ộ in Regular/Bold); advance widths are unchanged.
Renamed per OFL 1.1 §2 — "Carlito" is a Reserved Font Name. The files live in
`packages/ui/src/fonts/` (shared with sheets and slides, which alias Calibri/Aptos
to the same faces) and are referenced here as `@genoffice/ui/fonts/Carlito-*.ttf`.

Purpose: when a Word font declared by the document is missing on this machine, the
browser's silent fallback (Helvetica etc.) changes glyph widths, so line-break points
and pagination diverge from Word. Falling back to a metric-compatible font keeps
canvas line breaking aligned with Word, and stays consistent with the offline
pagination model (`tests/helpers/lo-fonts.ts` measures the same set of files).

Registration lives in `fonts.css`; family-name mapping in `cssFontFamily()` of `line-metrics.ts`.

"Aptos GO", "Aptos Display GO", "Aptos Narrow GO", "Bookman Old Style GO" and
"Century Gothic GO" are advance-matched derivatives built by
`tools/build-metric-fonts.py` (`AptosGO-*.ttf`, `AptosDisplayGO-*.ttf`,
`AptosNarrowGO-*.ttf` from Carlito, `BookmanOldStyleGO-*.ttf` from Caladea,
`CenturyGothicGO-*.ttf` from Liberation Sans;
manifest `refit.method: advance-matched`). The Word faces are not a scale of
their stand-ins (per glyph Aptos/Carlito spans 0.87 to 1.22, Bookman/Caladea
1.0 to 1.96), and a size-adjusted face per advance bucket drew letters of one
word at different heights. Each derivative subsets the base to the Latin
repertoire shared with the Word font, scales every outline horizontally to the
Word hmtx advance (times the corpus pair-kerning factor for Aptos, since the
renderer does not kern unless w:kern is on), applies one uniform vertical
factor (mean H/x ink ratio), and takes the general face's line box into
hhea/OS2; GPOS/GSUB/kern and hinting are dropped. The rangeless Carlito /
Caladea face stays as the non-Latin fallback. Carlito-based files are renamed
per OFL 1.1 §2. The Aptos Display source lives only in Word's cloud-font cache
(`cloud:` locator), so its cuts rebuild on a machine where Word has downloaded
the face. Pitch stays Calibri's 1.22 for Aptos
(`lineHeightFactor`), the hhea 1.1738 for Bookman and the probed 1.226 for Century
Gothic.
`tests/aptos-alias-metrics.test.ts` holds the Word-probed sentence widths
(2026-09-03, 2026-10-20); the Bookman widths live in the
`font-bookman-old-style-alias` truth fixture.

## CJK fallback

| Font                                    | Role                                       |
| --------------------------------------- | ------------------------------------------ |
| Noto Sans CJK SC (GB2312-subset woff2)  | fallback for heiti-style (sans) families   |
| Noto Serif CJK SC (GB2312-subset woff2) | fallback for songti-style (serif) families |

Source: [notofonts/noto-cjk](https://github.com/notofonts/noto-cjk) (SIL OFL 1.1),
subset with fonttools to all 7,445 GB2312 Han characters + CJK punctuation/fullwidth
forms + basic Latin
(`pyftsubset --text-file=gb2312 --unicodes="U+0020-024F,U+2000-206F,U+3000-303F,U+FF00-FFEF" --flavor=woff2`).
Rare characters outside the subset still fall through to system fonts (shown as
missing glyphs in minimal environments); bold is synthesized by the browser.

The serif subset also backs the `GenOffice Fullwidth TC` face (`fonts.css`), a
unicode-range shim (U+FF0D/FF0F/FF3C/FF3F/FF5E) slotted before Songti TC in the
Traditional Chinese serif chain: Songti TC draws those fullwidth glyphs at
~0.2-0.5em of ink inside the 1em advance, so a PMingLiU document's U+FF0F
rendered as a spaced half-width slash. Real PMingLiU (Windows) still wins by
chain order; advances are 1.0em everywhere, so line breaking is unchanged.

## Korean fallback

| Font                                 | Role                                                        |
| ------------------------------------ | ----------------------------------------------------------- |
| GenOffice Serif KR (subset woff2)    | Batang-metric stand-in for Korean serif families            |
| GenOffice Sans KR (subset woff2)     | fallback for Korean sans families (Malgun etc.)             |
| GenOffice Che Latin KR (ASCII woff2) | half-width Latin for BatangChe/GulimChe/DotumChe/GungsuhChe |

Source: Noto Serif/Sans CJK KR Regular from [notofonts/noto-cjk](https://github.com/notofonts/noto-cjk)
(SIL OFL 1.1), subset with fonttools to the 2,350 KS X 1001 syllables + jamo
(U+1100-11FF, U+3130-318F) + basic Latin/CJK punctuation/fullwidth forms
(`U+0020-024F,U+2000-206F,U+3000-303F,U+FF00-FFEF`), then hmtx-normalized to the
metrics of the Windows faces Word substitutes for missing Korean fonts: hangul
syllables/compatibility jamo → 1.0em (Noto CJK KR ships 0.92/0.966em, which
would shift line breaks ~8% vs Word), serif digits → 0.596em and space →
0.333em (measured Batang values), sans Basic Latin (U+0020-007E, U+00A0) →
measured Malgun Gothic advances (space 0.352em, digits 0.551em; Noto's 0.224em
space alone drifted Korean sans line breaks ~3%/line —
`tools/normalize-kr-sans-hmtx.py`, asserted by `tests/kr-font-metrics.test.ts`);
the CJK brackets U+3008-3011/3014-3015/300C-300F and U+203B are proportional
in Malgun (0.49-0.60em) and take its advances too, as do Latin-1 Supplement
(U+00A1-00FF; middle dot 0.219em vs Noto's 0.561em, the usual Korean list
separator) and the General Punctuation glyphs Malgun carries (dashes, quotes,
bullet, ellipsis).
The printable Latin outlines are also horizontally transformed to the measured
ink widths and side bearings of Batang/Malgun
(`tools/normalize-kr-latin-metrics.py`,
`tools/scale-kr-sans-latin-ink.py`).

`GenOfficeCheLatinKR.woff2` is an ASCII-only derivative of GenOffice Sans KR.
`tools/build-kr-che-latin-font.py` gives its Noto-derived outlines fixed 0.5em
advances and transforms them to measured DotumChe ink boxes. Microsoft Office
fonts are build-time measurement references only; no Microsoft outlines are
included. All three derivatives are renamed because the upstream OFL notices
reserve the name "Source"; "Noto" is the distribution family name, not the
Reserved Font Name. Conjoining jamo keep native advances (shaping). Word
counterpart line factors live in `lineHeightFactor()` of `line-metrics.ts`.
The Sans/Che source copyright (Adobe 2014–2021 and Google LLC), Serif source
copyright (Adobe 2017–2024), and full OFL 1.1 text are in `LICENSE-OFL.txt`.

### GenOffice Gothic KR

| Font                               | Role                                            |
| ---------------------------------- | ----------------------------------------------- |
| GenOffice Gothic KR (subset woff2) | real-metric face for NanumGothic-declaring docs |

Source: NanumGothic Regular from [google/fonts](https://github.com/google/fonts/tree/main/ofl/nanumgothic)
(SIL OFL 1.1). Word for Mac renders NanumGothic documents with the OS
_downloadable_ Nanum asset (FontServices subset Chromium cannot see): hangul
0.94em, space 0.28em, digits 0.606em (M3 probe 2026-08-14), while the
Batang-normalized subset above ships 1.0/0.333/0.596 — +6.4% per hangul line.
Subset to the same ranges as the KR fallbacks (KS X 1001 syllables + jamo +
Basic Latin/punctuation/fullwidth forms), advances **unmodified**
(`tools/build-gothic-kr-font.py`) and checked in as
`GenOfficeGothicKR-Regular-subset.woff2`. Renamed per OFL (the upstream
Reserved Font Names include "Nanum" and "NanumGothic"; subsetting is a
modification). The exact NHN copyright/Reserved Font Name notice and the full
OFL 1.1 text are in `LICENSE-OFL.txt`.

### GenOffice UI Kana JP

| Font                                      | Role                                                |
| ----------------------------------------- | --------------------------------------------------- |
| GenOffice UI Kana JP (Regular/Bold woff2) | Meiryo UI-advance kana/JP punctuation for the alias |

Source: Noto Sans JP variable font from [notofonts/noto-cjk](https://github.com/notofonts/noto-cjk)
(SIL OFL 1.1), instanced at wght 400/700. Word for Mac renders Meiryo UI with
its private copy whose kana are proportional (Word probe 2026-09-03: あ
0.816em, う 0.639em, ア 0.754em, ideographic space and 、。 0.664em, corner
brackets and ・ 0.5em) at full glyph height; the Hiragino fallback keeps them
at 1em, and a size-adjust alias shrinks height along with width. Subset to
U+3000-30FF code points whose Meiryo UI advance differs from 1em, each glyph
given that exact advance (`tools/meiryo-ui-kana-advances.json`) with the
outline condensed horizontally to fit; vertical metrics set to the Hiragino
class (0.88/-0.12) the glyphs sit next to (`tools/build-meiryo-ui-kana-font.py`).
Renamed per OFL ("Source" is a Reserved Font Name of the upstream and the
outlines are modified).

### GenOffice PMincho Kana JP

| Font                                      | Role                                                 |
| ----------------------------------------- | ---------------------------------------------------- |
| GenOffice PMincho Kana JP (Regular woff2) | MS PMincho-advance kana/JP punctuation for the alias |

Source: Noto Serif JP variable font from [notofonts/noto-cjk](https://github.com/notofonts/noto-cjk)
(SIL OFL 1.1), instanced at wght 400. Word for Mac renders MS PMincho with its
private copy whose kana are proportional glyph by glyph (0.50-0.98em,
ideographic space and comma/period 0.664em, brackets 0.5em) at full glyph
height; the Hiragino fallback keeps them at 1em. Subset to the kana and
punctuation code points whose MS PMincho advance differs from 1em, each glyph
given that exact advance (`tools/ms-pmincho-kana-advances.json`) with the
outline centred in it and narrowed only when its ink would not fit; vertical
metrics set to the Hiragino class (0.88/-0.12) the glyphs sit next to
(`tools/build-pmincho-kana-font.py`). Word synthesizes the bold cut on the same
advances, so the one instance serves both. Renamed per OFL ("Source" is a
Reserved Font Name of the upstream and the outlines are modified).

## Poppins (M365 cloud font)

| Font                             | Role                                 |
| -------------------------------- | ------------------------------------ |
| GenOffice Poppins (subset woff2) | real face for Poppins-declaring docs |

Source: Poppins Regular/Bold from [google/fonts](https://github.com/google/fonts/tree/main/ofl/poppins)
(SIL OFL 1.1). Poppins is an M365 cloud font: Word downloads the real face and
lays out with its metrics (line box hhea = typo = 1.500em; Word probe
2026-09-01 measured factor exactly 1.500 at 10/12/16/28pt, regular and bold,
with the PDF embedding Poppins-Regular/Bold), while the Helvetica-class
fallback runs ~12.6% narrower per line and 1.172-spaced — a 13-page document
paginated as 11. Subset to Latin + Latin Extended + punctuation/currency,
advances and vertical metrics **unmodified** (`tools/build-poppins-font.py`),
checked in as `GenOfficePoppins-{Regular,Bold}-subset.woff2`. Renamed (no
Reserved Font Name upstream) so a locally installed Poppins wins by chain
order. Italic synthesizes oblique from these faces.

## DM Sans (Google Fonts)

| Font                             | Role                                 |
| -------------------------------- | ------------------------------------ |
| GenOffice DM Sans (subset woff2) | real face for DM Sans-declaring docs |

Source: DM Sans 1.200 Regular/Bold statics from [google/fonts](https://github.com/google/fonts/tree/af0704e25dfad3e8999a2955cbbdfa2b28099617/ofl/dmsans)
(SIL OFL 1.1; the current upstream is a variable font whose instances no
longer share the 1.200 advances). Word lays a DM Sans document out with the
installed Google Fonts face: corpus 2026-09-30 PDFs embed DMSans-Regular/Bold
whose hmtx equals the 1.200 statics glyph for glyph (hhea = typo = win =
992/-310/0, line box 1.302em, 9 pt body pitch 11.7), while the Helvetica-class
fallback runs ~7% narrower per line and 1.15-spaced. Subset to Latin + Latin
Extended + punctuation/currency, advances and vertical metrics **unmodified**
(`tools/build-dm-sans-font.py`), checked in as
`GenOfficeDMSans-{Regular,Bold}-subset.woff2`. Renamed (no Reserved Font Name
of its own upstream) so a locally installed DM Sans wins by chain order.
Italic synthesizes oblique from these faces.

## Barlow (M365 cloud font)

| Font                            | Role                                |
| ------------------------------- | ----------------------------------- |
| GenOffice Barlow (subset woff2) | real face for Barlow-declaring docs |

Source: Barlow 1.408 Regular/Bold statics from [google/fonts](https://github.com/google/fonts/tree/main/ofl/barlow)
(SIL OFL 1.1). Barlow is an M365 cloud font: Word downloads the real face
(corpus 2026-11-19: the PDF embeds Barlow-Bold, a 36 pt heading paces 43.2 pt =
hhea 1000/-200/0; the cloud copy's hmtx equals the upstream statics glyph for
glyph), while Helvetica Bold runs ~10% wider. Subset to Latin + Latin Extended

- punctuation/currency, advances and vertical metrics **unmodified**
  (`tools/build-barlow-font.py`), checked in as
  `GenOfficeBarlow-{Regular,Bold}-subset.woff2`. Renamed (no Reserved Font Name
  upstream) so a locally installed Barlow wins by chain order. Barlow Condensed
  keeps its size-adjusted alias.

## Tamil fallback

| Font                    | Role                                     |
| ----------------------- | ---------------------------------------- |
| GenOffice Tamil (woff2) | Latha-metric stand-in for Tamil families |

Source: Noto Sans Tamil Regular from [notofonts](https://github.com/notofonts/notofonts.github.io)
(SIL OFL 1.1). Word substitutes missing Tamil families with Latha; Chromium's
macOS fallback (Tamil Sangam MN) shapes ~27% narrower (M3 probe: sentence R
0.728, space 0.39×), far past what size-adjust can fix without inflating glyph
ink (137%). Advances are rewritten to Latha's: the 109 cmap-shared codepoints
exactly, remaining glyphs (GSUB conjunct/matra outputs) by the median
Tamil-letter ratio (`tools/build-tamil-font.py`; shaped sentence R vs Latha
0.994, every probe sentence within ±2.3%). The face ships no Latin letters
(upstream Noto Sans Tamil has none); Latin falls through the chain. Renamed
per OFL ("Noto" is a Reserved Font Name; advances are modified).

## Thai fallback

| Font                                   | Role                                                    |
| -------------------------------------- | ------------------------------------------------------- |
| GenOffice Cordia (Regular/Bold woff2)  | Cordia New-metric stand-in for Thai families Word lacks |
| GenOffice Sarabun (Regular/Bold woff2) | TH SarabunPSK-metric stand-in (Word ships that face)    |

Word for Mac ships Cordia New and TH SarabunPSK in its DFonts and substitutes
Cordia New for every other Thai family (TH SarabunIT9, Angsana New, the UPC
faces...; probe 2026-11-03, doc2docx sample 059: 16pt text paces 18.4pt =
Cordia New hhea 1.147). macOS has neither, and Chromium's Thonburi fallback
advances ~1.75x wider at a 1em design size, so Thai documents wrapped early and
overflowed pages. `tools/build-thai-font.py` takes Noto Sans Thai Regular/Bold
(OFL) and fits each glyph to the Word face: outlines scaled horizontally to the
Word advance of their code point (variants and ligatures follow the code points
in their glyph names, marks the median letter factor), one vertical factor
(median consonant ink height, ~0.72) down to the small Thai design size, GPOS
mark/mkmk anchors moved with their glyph, `kern` and hinting dropped, advances
and vertical metrics from the Word face. The Latin repertoire is Liberation Sans
size-adjusted to the Word face's Latin advances (family manifests
`genoffice-cordia.json` / `genoffice-sarabun.json`). Renamed per OFL 1.1 ("Noto"
is a Reserved Font Name). `tests/thai-font-metrics.test.ts` holds the advance
and ink contract; the line factors (1.147 / 1.31) live in `line-factors.json`.

Legacy Windows Thai fonts keep pre-positioned consonant, vowel and tone-mark
forms at U+F700-F71A and older documents store those code points; Word draws
them from its Thai face. The build maps them to the matching Noto variants
(`LEGACY_PUA`: `.narrow` left-shifted, `.small` raised or lowered, `.less`
without the lower part), and the Latin faces' range leaves U+F700-F71A to the
Thai face; before, they fell to Liberation Sans' .notdef box.

## Bengali fallback

| Font                      | Role                                         |
| ------------------------- | -------------------------------------------- |
| GenOffice Bengali (woff2) | Nirmala UI-metric stand-in, Regular and Bold |

Source: Noto Sans Bengali Regular/Bold from [notofonts](https://github.com/notofonts/notofonts.github.io)
(SIL OFL 1.1). Word for Mac renders Nirmala UI for real (M365 cloud font);
macOS has no twin and Chromium's fallback (Kohinoor Bangla) shapes ~8%
narrower, so a two-page Bengali notice fits one page. Advances are rewritten
to Nirmala UI's: the 132 cmap-shared codepoints exactly (86% of a legal
notice's shaped width), remaining glyphs (conjuncts, half forms) by one scale
fitted so the corpus' shaped width matches (`tools/build-bengali-font.py`;
body paragraphs within 0.98-1.02, every paragraph within 0.93-1.07). The face
ships no Latin letters or ASCII digits/periods (upstream has none); those fall
through the chain to Kohinoor Bangla. Renamed per OFL ("Noto" is a Reserved
Font Name; advances are modified).

Shonar Bangla (another M365 cloud face) reuses these files as "Shonar Bangla
GO": its Bengali advances are 0.69 of Nirmala UI's at a near-constant ratio, so
one size-adjusted face per weight under the cloud font's hhea box is enough
(manifest `shonar-bangla-go.json`).

## Arabic fallback

| Font                             | Role                                                     |
| -------------------------------- | -------------------------------------------------------- |
| Noto Naskh Arabic (subset woff2) | fallback for naskh/serif-class Arabic families (default) |
| Noto Sans Arabic (subset woff2)  | fallback for kufi/sans-class Arabic families             |

Source: Noto Naskh/Sans Arabic Regular from [notofonts/arabic](https://github.com/notofonts/arabic)
(SIL OFL 1.1), subset with fonttools to the Arabic blocks + presentation forms +
digits/punctuation, keeping all shaping features
(`pyftsubset --unicodes="U+0020-024F,U+0600-06FF,U+0750-077F,U+08A0-08FF,U+FB50-FDFF,U+FE70-FEFF,U+2000-206F" --layout-features='*' --flavor=woff2`).
Names are kept ("Noto ..."): glyphs and advances are unmodified, so the OFL
Reserved Font Name clause does not apply. The upstream fonts carry no Latin
letters (only digits/punctuation); Latin text in a cs-font run falls through to
the rest of the chain. Word substitutes a missing Arabic font with a naskh-style
serif, so unknown Arabic families default to the Naskh chain.

## Story view writing faces

| Font                      | Role                                             |
| ------------------------- | ------------------------------------------------ |
| Monaspace Neon (variable) | the writing view's default face (`--story-face`) |
| IBM Plex Mono Reg/Bold    | its mono fallback in the same stack              |

Source: Monaspace Neon from [githubnext/monaspace](https://github.com/githubnext/monaspace)
release v1.400 (`Variable Fonts/Monaspace Neon Var.ttf`, SIL OFL 1.1); IBM Plex
Mono Regular/Bold statics from [Google Fonts](https://fonts.google.com/specimen/IBM+Plex+Mono)
(SIL OFL 1.1). The story view names these two families first
(`styles.css --story-face`, followed by installed writing fonts and system
fallbacks); bundling them keeps the writing view's type identical on machines
that have neither installed, without webfont fetches.

Both ship **unmodified upstream files under their own family names** — no
subsetting, no renames — so the OFL Reserved Font Name clause (GitHub reserves
"Monaspace"; IBM reserves "Plex") does not apply. Monaspace Neon is the
upstream variable TTF (glyf outlines, wght 200–800): one file covers regular
through bold, and it meets the TrueType-outline rule under "Outline format"
(the upstream webfonts are CFF and would print as Type3 paths). The variable
file carries the Latin repertoire; CJK and other scripts fall through the
`--story-face` stack to the system faces as before. Registration lives in
`fonts.css` ("Writing-view faces").

## PUA blanker

| Font                              | Role                                             |
| --------------------------------- | ------------------------------------------------ |
| GenOffice PUA Blank (woff2, 312B) | blank 1em glyph for all of U+E000-F8FF (BMP PUA) |

Generated from scratch by `tools/build-pua-blank-font.py` (no upstream font;
two glyphs, both empty). Chromium never system-falls-back for Private Use
codepoints: an unmapped PUA character renders the chain's primary font's
`.notdef`. Chains headed by a real face (Calibri, Carlito GO) therefore draw
tofu boxes for AI-residue PUA tokens, while Word — and chains headed by the
bundled CJK subsets, whose subsetted `.notdef` is blank — show nothing. This
face sits in the Aptos chain and behind the range-limited `Noto Sans/Serif
CJK GO` aliases so PUA stays invisible there too.

## Outline format

Every bundled face carries TrueType (glyf) outlines. Chromium's PDF backend
(Skia, `printToPDF`) cannot embed CFF-flavoured faces: each glyph drawn with
one lands in the exported PDF as a Type3 path procedure instead of an embedded
font (no font name in the viewer, unreliable text selection and search).
Noto Sans/Serif CJK SC and the three Noto-derived KR faces (GenOffice Sans KR,
GenOffice Serif KR, GenOffice Che Latin KR) come from CFF sources, so the last
build step for them is `tools/convert-cff-to-glyf.py`: cu2qu at 1 font unit,
glyph order, cmap, advances, OS/2, hhea/vhea, name and layout tables carried
over byte for byte (the script asserts it), VORG dropped with each vertical
origin kept in vmtx. Only outlines change, so the OFL Reserved Font Name
"Source" (not part of any shipped family name) stays unused.

`tools/scale-kr-sans-latin-ink.py` and `tools/build-kr-che-latin-font.py`
edit CFF charstrings: run them on a CFF build, then convert. Those charstrings
also carried their own widths, which no longer matched the normalized hmtx
(hangul 0.92em, `A` 1.275em in GenOffice Sans KR). Chromium on Windows
measured the CFF faces with those widths (probe 2026-10-31) while macOS used
hmtx; glyf has no widths of its own, so hmtx now holds on every platform.
