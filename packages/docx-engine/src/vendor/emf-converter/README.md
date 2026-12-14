# Vendored: emf-converter

Upstream: emf-converter 2.0.2 (Apache-2.0) — https://github.com/ChristopherVR/emf-converter

`index.mjs` / `index.d.mts` are the published npm dist files, plus local WMF fixes
(marked below); wrapper-level changes still go in `src/metafile.ts`.

Local modifications to `index.mjs` (2026-08, GenOffice):
- LOGFONT16 FaceName read at offset +18 (upstream read +14, landing in the
  precision/quality bytes, so every WMF font family came out empty)
- Font escapement parsed and applied (rotated text), TA_* text alignment honored
- Symbol fonts (Wingdings/Webdings/Symbol/…) remap chars to the U+F0xx PUA
- META_PATBLT filled with the current brush (PATCOPY/BLACKNESS/WHITENESS)
- META_DIBCREATEPATTERNBRUSH approximated as a solid brush (DIB average color)
- Unhandled object-creating records still claim a WMF object-table slot, keeping
  SELECTOBJECT indices aligned
- EMF window→viewport mapping normalized back into canvas space: gmx/gmy/gmw/gmh
  now offset by rclBounds and scale by canvas/bounds (files with
  SETVIEWPORTEXTEX drew at reference-device scale — ignoring dpiScale — and
  files with a non-zero bounds origin drew fully off-canvas); viewport defaults
  changed to an identity window→viewport mapping to match
- META_DIBBITBLT / META_DIBSTRETCHBLT / META_STRETCHDIB implemented (upstream
  dropped every WMF-embedded DIB, e.g. OLE preview icons); SRCAND/SRCPAINT/
  SRCINVERT approximated with multiply/lighter/difference composites; the
  bitmap-less variant is detected per MS-WMF 2.3.1.2/2.3.1.3
  (RecordSize words == (RecordFunction >> 8) + 3 — an earlier local version
  added the 6-byte header on top and never matched)
- WMF without a placeable header derives logical bounds from the leading
  SETWINDOWORG/SETWINDOWEXT records instead of assuming 800×600
- EMR_ALPHABLEND implemented (Word 2007-era OLE icon previews draw the icon
  bitmap with it): 32bpp DIB decoded with its real alpha channel (AC_SRC_ALPHA
  premultiplied colors un-premultiplied), SrcConstantAlpha applied via
  globalAlpha, source sub-rect scaled onto the destination
- EMF canvases replay in rclFrame space (converted to device units via
  szlDevice/szlMillimeters) when rclBounds clearly disagree with the frame
  (>1% per edge). Word maps the frame onto the picture extent, so a
  bounds-tight canvas got stretched to the frame's aspect by the display box
  (e.g. OLE preview text filling a third of a page-wide frame drew giant and
  deformed); matching frames keep the established bounds mapping
- EMF+ dual-mode files (EmfPlusHeader flag bit 0) replay the EMF+ records only; the
  GDI fallback records are painted just inside an EmfPlusGetDC window (MS-EMFPLUS
  2.3.1.3), instead of drawing every shape and caption twice
- EMR_EXTTEXTOUTW honours the Dx advance array (per-glyph placement, ETO_PDY),
  TA_UPDATECP current-position text, ETO_CLIPPED / ETO_OPAQUE rectangles and the
  symbol-font PUA remap; substituted fonts no longer overrun or hide neighbours
- EmfPlusDrawDriverString: GlyphPos follows the glyph array without padding (odd
  glyph counts read garbage positions), every glyph is placed at its own position,
  the optional TransformMatrix is applied, glyph-index strings (no CmapLookup) skip
- EMF+ page coordinates map through the GDI bounds origin and canvas scale
  (deviceMap) so dual-mode fills line up with their GDI text and survive canvas
  clamping; nested metafiles keep the plain dpi scale
- EMF+ images are painted in z-order: files with image objects replay twice — a dry
  pass collects the payloads, they are decoded, the real pass draws each in place
- Continued EMF+ objects (64 KiB chunks) reassemble across EMR_COMMENT records and
  finish when the declared TotalObjectSize is reached; every chunk drops its 4-byte
  size prefix (only the first was skipped, so multi-chunk PNG/JPEG payloads and nested
  metafiles came out corrupt or never completed)
- LOGFONTW FaceName read at offset +32 (upstream read +28, landing in the
  OutPrecision/ClipPrecision/Quality/PitchAndFamily bytes — GDI+-generated EMFs
  set those non-zero, prefixing the family with control chars; the invalid CSS
  ident made `ctx.font` assignment fail silently and text drew at the default
  10px); mapFontFamily now also strips control chars and quotes non-generic
  families so a corrupt facename can never drop the font size again
- EmfPlusBitmap BitmapDataType compared against the MS-EMFPLUS values (Pixel = 0,
  Compressed = 1; upstream tested 1/2, so no EMF+ image object ever decoded and
  every EmfPlusDrawImage painted nothing — e.g. a PowerPoint master background
  wrapped as EMF+ rendered as a blank white page)
- EMR_CREATEDIBPATTERNBRUSHPT / EMR_CREATEMONOBRUSH implemented as repeating canvas
  patterns (upstream left them unhandled, so the previously selected solid brush
  painted the PATCOPY blits — Excel OLE previews drew their dotted cell borders as
  solid lines); the tile is blown up to the device scale without smoothing, since GDI
  tiles a pattern brush in device pixels (a 1-px checkerboard at 2x otherwise averages
  to grey once the picture is fitted to the page)
- Font strings carry a `sans-serif` generic fallback after the (quoted) facename; an
  unknown facename otherwise fell to the browser default serif, so CJK Office text in
  EMF previews (Meiryo UI, MS PGothic) drew in Mincho/Song
- EMR_EXTTEXTOUTW horizontal alignment tests the TA_CENTER/TA_RIGHT bit pair as a
  value (upstream tested `& 2` after `& 6`, so TA_CENTER (6) fell through to
  right-aligned and an OLE icon's centered caption lost its leading characters)
- EMF+ ObjectType constants follow MS-EMFPLUS 2.1.1.22 (Region = 4,
  ImageAttributes = 8; upstream had the two swapped) and a region object with
  RegionNodeCount 0 (a single leaf node) parses. Office chart pictures clip the
  plot with SetClipRect and widen the clip back with SetClipRegion; the region
  never resolved, so titles, legends and axis labels outside the plot area
  vanished
- META_TEXTOUT / META_EXTTEXTOUT honour TA_UPDATECP like EMR_EXTTEXTOUTW already
  did: with the flag set the record coords are ignored in favor of the current
  position, and the position advances by the measured text extent. MathType OLE
  previews place every run with MOVETO + a zero-coord text record, so all runs
  stacked at the origin (a MathType equation rendered as its fraction line only,
  genoffice#2316)
- META_EXTTEXTOUT honors its Dx array (per-glyph logical advances) and
  advances the TA_UPDATECP current point by the Dx sum, so MathType previews
  that interleave runs keep their spacing instead of packing glyphs by the
  substitute font's widths
- `symbolTextMap` option: host-supplied Unicode decode for Symbol/Wingdings
  text (the wrapper passes `decodeSymbolText`), so a MathType "=" or "+" in
  the Symbol face renders on macOS/Linux instead of the U+F0xx PUA tofu
- WMF strings decode in the font's code page: LOGFONT charset 128/129/134/136
  -> Shift_JIS/EUC-KR/GBK/Big5, and with charset 0 the code page is inferred
  from a non-ASCII facename (CJK MathType previews write GBK bytes for both
  the face and the text under charset 0); the per-byte Dx array is folded to
  one advance per decoded glyph
- WMF pen widths scale by the window-to-canvas ratio like coordinates do
  (the replay set no `devScale`, so a 16-unit pen on a 3700-unit-wide picture
  drew 16 px thick and clip-art outlines swallowed their fills)
- Dual-mode EMF+ files: the suppressed fallback's SaveDC/RestoreDC no longer touch the
  canvas — they snapshot and restore the DC alone (drawing state plus window/viewport
  mapping) in a dedicated stack, so a mapping a fallback block sets inside its own
  bracket does not reach the GetDC run after it, and the brackets can no longer pop or
  interleave with the clip saves the EMF+ stream owns. Prism-style charts (dozens of
  GetDC runs between EMF+ comments) accumulated stale clips and lost most content
  (genoffice#2601; ported from upstream emf-converter 67ecf34)
- EmfPlusSetPageTransform outlives the EMR_COMMENT it arrived in (page unit and scale
  persist in the shared EMF+ state, like the transform and clip already did), and the
  header's LogicalDpiX/Y are read as the UInt32 pair they are (MS-EMFPLUS 2.3.2.1) to
  convert Point/Inch/Document/Millimeter units per axis instead of a fixed 96 DPI.
  World, unknown units and non-positive scales are ignored, as GDI+ ignores them
  (upstream emf-converter 311bfa6; genoffice#2601)
- The EMF+ drawing records the vendored 2.0.2 skipped are implemented: FillRegion,
  FillClosedCurve, DrawClosedCurve, DrawCurve and DrawBeziers, plus the rect form of
  BeginContainer. Splines become the cubic Bezier segments GDI+ converts them to
  (tangent i = tension/3 × (P[i+1] − P[i−1]); a segment runs P[i], P[i]+T[i],
  P[i+1]−T[i+1], P[i+1]; a closed one wraps round), points read in all three
  encodings (float32, C-flag 16-bit, P-flag relative EmfPlusPointR — GDI+'s one-byte
  top-bit-set form, not the swapped one MS-EMFPLUS 2.2.2.21/22 states), FillRegion
  paints the region object's flattened shapes through the clip, and BeginContainer
  composes the src→dest rect mapping (unit from the flags, converted at the header
  DPI) onto the world transform, starting the container at the Display page unit;
  Save/Restore and NoParams containers now bracket the page unit with the transform
  (genoffice#2601 follow-up; spline and container semantics ported from upstream
  emf-converter)
- EMF+ Save/Restore and containers also bracket the clip (the graphics state GDI+
  saves includes it): Prism graphs clip the plot area inside a Save/Restore pair, the
  clip outlived the Restore and cut the axis titles and P-value brackets drawn after
  it. EmfPlusFont sizes convert from their SizeUnit (UnitPoint in Prism and most
  writers) through the page unit instead of being read as pixels, which drew text at
  72/96 of its size. Pens apply the PenDataDashedLine custom dash array, and DrawPath
  applies the full pen (it set colour and width only, inheriting the last stroke's
  dash) (genoffice#2601)
