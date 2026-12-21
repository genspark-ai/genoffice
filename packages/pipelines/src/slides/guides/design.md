# Designing a deck from a spec

The same workflow the GenOffice app runs when it generates a presentation, written for an agent that does the thinking itself and lets the engine do the building. In the app every stage is a separate model call; here every stage is a separate file, and the CLI checks each file before the next stage may start. The design guidance below is word for word what the app's own model calls are given. Work top-down; never start by placing elements.

Files of one deck, in a folder of their own (`deck/`):

| Stage     | File                                                         | Check                                                                                                                |
| --------- | ------------------------------------------------------------ | -------------------------------------------------------------------------------------------------------------------- |
| 1 style   | `deck/style.json`                                            | read it back before every page                                                                                       |
| 2 outline | `deck/outline.json`                                          | `genoffice slides check deck/outline.json --json`                                                                    |
| 3 pages   | `deck/pages/01.json`, `02.json`, … one file per outline page | `genoffice slides check deck/pages/NN.json --json` after writing each (also against the outline entry and the style) |
| 4 build   | `deck/deck.pptx`                                             | `genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/deck.pptx --json`             |
| 5 QC      | `deck/shots/*.png`                                           | `genoffice slides render`, `genoffice slides audit`, `genoffice slides replace`                                      |

Never put more than one page in a file, and never write a page before its outline entry exists: the build refuses to run until every outline page has its file, and a page written in one focused step with the style and its brief in front of you is what keeps a 20-page deck consistent. Keep the three files together: `slides check`, `create --spec` and `slides replace` look for `outline.json` and `style.json` beside the page files and one folder up, resolve the style's names on every page, check every page against its outline entry (file `NN.json` is entry `pages[N-1]`) and against the style's colors, and say so in `detail.notes` when either file is missing. (A deck that has a `style.md` from an earlier version is still checked against the colors that file names.)

## 0. Check what the machine can do

Run `genoffice capabilities --json` once. It reads GenOffice's own settings and reports, without a network call, whether web search, image search, image generation and media analysis are configured (a Genspark login with cloud tools on, or a key the user entered in Settings). Only when a feature is configured may the deck use it; when nothing is configured, work from the material you have and compose with typography, color and shapes instead of photos. Never ask the user to configure a key just for a deck. `detail.fonts` lists the font families this machine has, by script: every font the deck style names comes from that list, written exactly as listed. A page is measured in those fonts; a name the machine does not have under that spelling (a weight in the name, another name for a family, a family nobody installed) is settled onto one it has before anything is measured, and `slides check` and `create` say which in `detail.fonts.replaced`: write the `used` family into `style.json` when it is not the one you meant.

## 1. The style first (one per deck)

Design the deck's visual style before any content and write it to `deck/style.json`, one JSON object in this shape with your own values; re-read that file before every page.

```json
{{style_shape}}
```

{{style_guide}}

What the user said about the look (a color, a mood, a brand, a logo they handed you) comes first; put a logo or brand picture they gave you on the pages as an image element with its local path.

## 2. Outline, page by page

Write `deck/outline.json`: `{"topic":"…","core_hook":"…","pages":[{"title":"","type":"","layout":"","brief":"","image_queries":[]}]}`. A deck that is not 16:9 says so here, once: `"size": [width, height]` in px (`[960, 720]` 4:3, `[1123, 794]` A4 landscape, `[794, 1123]` A4 portrait, `[720, 720]` square, `[720, 1280]` 9:16); every page is then laid out, checked and built on that canvas, and the layouts are planned for its shape.

{{outline_guide}}

Only when `genoffice capabilities` reports image generation: {{generated_pictures}} `genoffice slides images` makes them. Without image generation an outline has no `image_prompts`.

Layout names in common use (a vocabulary, not a menu):
{{layout_library}}

Then `genoffice slides check deck/outline.json --json`: errors (a missing title, type, layout or brief, filler copy such as `XX%` or lorem, a missing core hook) exit 1 and must be fixed in the file; warnings are advice. A stand-in word (`TBD`, `N/A`, `TODO`) is a warning: it stays where the material has no value, and is never replaced by an invented one.

- Facts: every figure and name comes from the material you have, which you read yourself. With web search configured, look up what a brief needs before writing pages (`genoffice search "<query>" --json`). Without material and without search, tell the user which figures are illustrative; never present invented numbers as facts.
- Photos: with image search configured, run `genoffice slides images deck/outline.json --json` once the outline passes its check (`--page n` for one page). It searches every query of the outline once, saves the results that download under `deck/assets`, suggests each page a picture no other page was given (`detail.pages[].queries[].suggested`) and writes one contact sheet per query, `deck/assets/sheets/pNN-qM.png`, with the candidates side by side under their numbers. With image generation configured, the same call makes the pictures the outline lists in `image_prompts` in the deck's palette and look (saved under `deck/assets/generated/`; a query entry with `generated: true`, whose `suggested` is the file's path): such a picture is its page's own and goes on it as it is; without image generation they are left out and said so in `detail.notes`. Look at the sheet before a picture goes on a page (open the PNG; when you cannot see pictures, ask `genoffice media <file> --ask "What does this picture show?"`), then say what you saw, the way the app's own look answers: `genoffice slides images deck/outline.json --page <n> --pick "3, 1" --json` names the candidates that fit, the closest first (`--query "<the search>"` when the page has several). A slide with a photo is better than one without, so be generous: a candidate fits when it shows the subject of the search or of the slide, also when the time of day, the season or the angle is not the one asked for; leave out only one that plainly shows a different place, thing or topic, or a chart or screenshot of data the page is not about, and put one with a stock-site watermark or a caption printed across it after every clean one. When every candidate is plainly wrong, answer `--pick "none: <fewer, plainer words>"` (the name of the place or thing itself, without the mood or framing): that search is made once, its candidates come back on the same sheet, and you answer for them; when they are wrong too the page takes its first result rather than an empty picture slot. `suggested` is `first candidate` before a look and, after it, the page's picture: the closest fitting candidate no other page was given. `genoffice search --images "<query>" --max 5 --out deck/assets/<page> --json` fetches candidates for a photo the outline did not plan. Put the page's `suggested` `file` into the page's image element and keep its `sourceUrl` (the page the picture came from) for the closing page's credits: the `imageUrl` is often a search-provider proxy that says nothing about origin or license. Give the image box roughly the picture's aspect ratio; a portrait shot squeezed into a flat strip is center-cropped to a sliver and reported by `slides check`. With image generation configured, `genoffice image "<prompt>" --aspect 16:9 --out assets/p3.jpg` makes a photo or illustration in the deck's palette. With neither, plan pages that need no photo.

## 3. Write each page spec, one file at a time

For page N: re-read `deck/style.json` and the page's outline entry, resolve its `image_queries` to files or URLs, write `deck/pages/NN.json` (two-digit, one page object, see `genoffice guide slides spec`) echoing the entry's `title`, `type` and `layout` at the top of the object, and run `genoffice slides check deck/pages/NN.json --json`. It builds that page alone, measures it in its fonts and returns what a corrected page clears in `detail.fix` (dropped elements, a style name the deck style does not have, and the defects of the built page: out of bounds, text taller than its box or than the card behind it, overlaps), unreadable images in `detail.imageFailures` and, in `detail.advice`, findings that are no reason to write the page again (text said twice, an empty shape left out, a heavy crop), then checks the page against outline entry N (`detail.outline.findings`: an echoed field that disagrees or placeholder copy is an error and exits 1; a title missing from the page text or a planned photo without an image element is a warning) and against the style (`detail.style.offPalette`). In `fix`, "element N" is the N-th entry of the page's `elements`, counted from 0, and "element 3.1" is `children[1]` of the container at 3; `detail.measured` lists the text boxes the builder had to grow, with the height their text needs at their width, which is what pushed them into their neighbors. Correct the page once: fix every defect by moving or resizing boxes, by reducing a font size within what the style allows, or by shortening copy that cannot fit; keep the content, palette and composition, and change nothing the fixes do not need. Keep the corrected file when it has fewer defects than the first, then move to page N+1 with whatever remains. Do not batch pages: one page per step, checked, is the whole point.

The composition, the hierarchy and the emphasis of a page are yours to decide. Sizes, fonts and colors are written by the style's names (`"style": "title"`, `"fill": "surface"`), which is what keeps the pages alike. The page knows what comes before and after it from the outline: it leaves to its neighbors what they carry.

{{page_layout}}

**Notes, transition and page numbers**: give every page `notes`, two to five sentences the presenter can say, in the language of the slide: the point of the slide, the figure to stress, the bridge to the next one. Never paste the slide's own text. Give every page a `"transition"` (`fade`, `push`, `wipe`, `split` or `cover`): the one the deck style names, otherwise `fade`. A page number drawn on the slide is a run with `"field": "slideNumber"`, so it stays right after slides are moved.

**Content and assets**: photos only from sources you actually have (local files, search results, generated images); without them, compose with typography, color and shapes, and never fake a photo. Icons are path shapes or preset shapes; draw a path only when its outline is simple enough to get right. No emoji. Figures from the brief that are compared, trended or shares of a whole are a chart element, and rows and columns of facts a table element; never chart or tabulate figures the brief does not give. No placeholders of any kind.

## 4. Anti-patterns (each one is a defect; something the deck style or the page brief explicitly asks for is not one)

{{anti_patterns}}

Two lines on a page that say the same thing (a subtitle restating the chart caption) are reported by `slides check`; merge them.

## 5. Build, look, audit, fix

1. `genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/deck.pptx --json` (`--outline` may be left out when the file sits beside the folder). Page files are taken in name order; the build refuses to run while an outline page has no file or a page file disagrees with its entry. Read `detail.issues`, `detail.imageFailures`, `detail.outline.findings` and `detail.style.offPalette`: each names the page file.
2. `genoffice slides render deck/deck.pptx --out deck/shots --json` and look at every PNG (needs GenOffice installed). For each page, say first what is broken and where, as a person pointing at it would; a page with nothing to point at is left alone, and what you are unsure of is not a defect.
3. `genoffice slides audit deck/deck.pptx --json` for the geometry findings the eye misses. Element ids in the findings are the ones `genoffice slides read` and `genoffice slides apply` use.
4. Fix a page in its spec file and put it back with `genoffice slides replace deck/deck.pptx --slide <n> --spec deck/pages/NN.json --json` (slide n is page file n+1; the page is checked against outline entry n first); the other slides are untouched. Small nudges can also go through `genoffice slides apply` ops (`setTransform`, `setText`, `setTextStyle`, `setFill` …). Look at a page before changing it, fix a page once, and report what remains. A fix keeps the page: no element added or removed, no new color, the copy and the figures as they are, and nothing touched that has no defect.

In this round:

{{qc_defects}}
