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

Run `genoffice capabilities --json` once. It reads GenOffice's own settings and reports, without a network call, whether web search, image search, image generation and media analysis are configured (a Genspark login with cloud tools on, or a key the user entered in Settings). Only when a feature is configured may the deck use it; when nothing is configured, work from the material you have and compose with typography, color and shapes instead of photos. Never ask the user to configure a key just for a deck. `detail.fonts` lists the font families this machine has, by script: every font the deck style names comes from that list, written exactly as listed. A page is measured in those fonts; text in a family the machine does not have is measured by rule of thumb, and its boxes come out wrong.

## 1. The style first (one per deck)

Design the deck's visual style before any content and write it to `deck/style.json`, one JSON object in this shape with your own values; re-read that file before every page.

```json
{{style_shape}}
```

{{style_guide}}

What the user said about the look (a color, a mood, a brand, a logo they handed you) comes first; put a logo or brand picture they gave you on the pages as an image element with its local path.

## 2. Outline, page by page

Write `deck/outline.json`: `{"topic":"…","core_hook":"…","pages":[{"title":"","type":"","layout":"","brief":"","image_queries":[]}]}`.

{{outline_guide}}

Layout names in common use (a vocabulary, not a menu):
{{layout_library}}

Then `genoffice slides check deck/outline.json --json`: errors (a missing title, type, layout or brief, placeholder copy, a missing core hook) exit 1 and must be fixed in the file; warnings are advice.

- Facts: every figure and name comes from the material you have, which you read yourself. With web search configured, look up what a brief needs before writing pages (`genoffice search "<query>" --json`). Without material and without search, tell the user which figures are illustrative; never present invented numbers as facts.
- Photos: with image search configured, fetch candidates for a query with `genoffice search --images "<query>" --max 5 --out deck/assets/<page> --json`: every result is saved there and named in its `file`. Look at each saved picture before one goes on a page (open the file; when you cannot see pictures, ask `genoffice media <file> --ask "What does this picture show?"`). The first result is not the choice: place the one that shows what the search was for and belongs on this page, and a page whose candidates all show something else (another subject, another country or industry, a chart or screenshot of data the page is not about) is searched once more in fewer, plainer words (the name of the place or thing itself); when that search is wrong too, the page takes its first result rather than an empty picture slot. A picture with a stock-site watermark or a caption printed across it is chosen only when no clean one fits. The app looks at the candidates the same way before it designs a page. Put the chosen result's `file` or its `imageUrl` into the page's image element and keep its `sourceUrl` (the page the picture came from) for the closing page's credits: the `imageUrl` is often a search-provider proxy that says nothing about origin or license. Give the image box roughly the picture's aspect ratio; a portrait shot squeezed into a flat strip is center-cropped to a sliver and reported by `slides check`. With image generation configured, `genoffice image "<prompt>" --aspect 16:9 --out assets/p3.jpg` makes a photo or illustration in the deck's palette. With neither, plan pages that need no photo.

## 3. Write each page spec, one file at a time

For page N: re-read `deck/style.json` and the page's outline entry, resolve its `image_queries` to files or URLs, write `deck/pages/NN.json` (two-digit, one page object, see `genoffice guide slides spec`) echoing the entry's `title`, `type` and `layout` at the top of the object, and run `genoffice slides check deck/pages/NN.json --json`. It builds that page alone, measures it in its fonts and returns dropped elements, unreadable images and the defects of the built page in `detail.audit` (out of bounds, text taller than its box or than the card behind it, overlaps), then checks the page against outline entry N (`detail.outline.findings`: an echoed field that disagrees or placeholder copy is an error and exits 1; a title missing from the page text or a planned photo without an image element is a warning) and against the style (`detail.style.offPalette`). In `audit`, "element N" is the N-th entry of the page's `elements`, counted from 0, and "element 3.1" is `children[1]` of the container at 3; `detail.measured` lists the text boxes the builder had to grow, with the height their text needs at their width, which is what pushed them into their neighbors. Correct the page once: fix every defect by moving or resizing boxes, by reducing a font size within what the style allows, or by shortening copy that cannot fit; keep the content, palette and composition, and change nothing the fixes do not need. Keep the corrected file when it has fewer defects than the first, then move to page N+1 with whatever remains. Do not batch pages: one page per step, checked, is the whole point.

The composition, the hierarchy and the emphasis of a page are yours to decide. Sizes, fonts and colors are written by the style's names (`"style": "title"`, `"fill": "surface"`), which is what keeps the pages alike. The page knows what comes before and after it from the outline: it leaves to its neighbors what they carry.

{{page_layout}}

**Notes and page numbers**: give every page `notes`, two to five sentences the presenter can say: the point of the slide, the figure to stress, the bridge to the next one. Never paste the slide's own text. A page number drawn on the slide is a run with `"field": "slideNumber"`, so it stays right after slides are moved.

**Content and assets**: photos only from sources you actually have (local files, search results, generated images); without them, compose with typography, color and shapes, and never fake a photo. Icons are path shapes or preset shapes; draw a path only when its outline is simple enough to get right. No emoji. Figures from the brief that are compared, trended or shares of a whole are a chart element, and rows and columns of facts a table element; never chart or tabulate figures the brief does not give. No placeholders of any kind.

## 4. Anti-patterns (each one is a defect; something the deck style or the page brief explicitly asks for is not one)

{{anti_patterns}}

Two lines on a page that say the same thing (a subtitle restating the chart caption) are reported by `slides check`; merge them.

## 5. Build, look, audit, fix

1. `genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/deck.pptx --json` (`--outline` may be left out when the file sits beside the folder). Page files are taken in name order; the build refuses to run while an outline page has no file or a page file disagrees with its entry. Read `detail.issues`, `detail.imageFailures`, `detail.outline.findings` and `detail.style.offPalette`: each names the page file.
2. `genoffice slides render deck/deck.pptx --out deck/shots --json` and look at every PNG (needs GenOffice installed).
3. `genoffice slides audit deck/deck.pptx --json` for the geometry findings the eye misses. Element ids in the findings are the ones `genoffice slides read` and `genoffice slides apply` use.
4. Fix a page in its spec file and put it back with `genoffice slides replace deck/deck.pptx --slide <n> --spec deck/pages/NN.json --json` (slide n is page file n+1; the page is checked against outline entry n first); the other slides are untouched. Small nudges can also go through `genoffice slides apply` ops (`setTransform`, `setText`, `setTextStyle`, `setFill` …). Look at a page before changing it, fix a page once, and report what remains.

In this round:

{{qc_defects}}
