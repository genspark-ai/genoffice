# Markdown user themes

The Markdown editor's theme menu (the palette button in the ribbon) lists your
own themes next to the built-in ones. A theme is one CSS file.

## Adding a theme

1. In the theme menu, choose **Open themes folder…**. This creates and opens
   `<user data>/markdown-themes/`:
   - macOS: `~/Library/Application Support/GenOffice/markdown-themes/`
   - Windows: `%APPDATA%\GenOffice\markdown-themes\`
   - Linux: `~/.config/GenOffice/markdown-themes/`
2. Put a `.css` file there. It appears under **Your themes** in the menu.
3. Pick it. Saving the file again updates the open documents at once.

The menu name is taken from a comment on the first line, or else from the file
name:

```css
/* name: Legal brief */
```

Only plain `.css` files directly in the folder are listed. Subfolders,
symlinks, files over 512 KB and names containing quotes are skipped. If a
picked theme's file is removed, the editor goes back to the default theme.

## How a theme applies

A theme only changes how documents look in the editor. Saved files and
exports (PDF, Word, HTML, images) are not affected.

The file is applied only while its theme is picked, and only to the document:
the canvas around the page and the page itself. Rules that name anything else
in the window (the ribbon, the status bar, menus) match nothing. Inside the
file:

- write selectors as usual (`.doc-page`, `.doc-editor h1`);
- use `&` (or `:root`, `html`) for the canvas, where the canvas variables
  below are read;
- `@media` and `@supports` blocks are allowed; `@keyframes` are allowed and
  renamed for the theme, so the app's own animations are not replaced;
- `@font-face` is allowed with installed fonts (`local(...)`) or a font
  embedded as a `data:` URL;
- a theme loads nothing: `@import` is removed, and a property whose value uses
  a URL other than a `data:` URL (`url(...)`, `image-set(...)`) is dropped,
  also when the URL is in a `var()` fallback. Use fonts installed on the
  computer, by name, and embed small pictures as `data:` URLs;
- a property is also dropped when its value cannot be read as plainly free of
  URLs: a backslash escape outside a quoted string (`"\201C"` inside quotes is
  fine), a closing bracket or a comment with no space before the next word
  (`var(--a)var(--b)`; write `var(--a) var(--b)`), or `attr()` in any form
  other than `attr(name)`;
- custom properties and `var()` work as usual, in shorthands too
  (`border: 1px solid var(--line)`); `@property`, `@layer`, `@container` and
  other at-rules not listed above are removed.

## What a theme can target

These are the names the built-in themes use; they are kept stable for user
themes.

The paper (set them on `.doc-page`):

| Variable                                                            | Used for                                |
| ------------------------------------------------------------------- | --------------------------------------- |
| `--md-paper-light`, `--surface`                                     | the page background                     |
| `--text`, `--text-primary`                                          | body text                               |
| `--text-secondary`, `--text-muted`, `--text-tertiary`, `--text-dim` | secondary text (captions, placeholders) |
| `--border`, `--border-strong`, `--border-subtle`                    | rules, table and quote borders          |
| `--surface-subtle`, `--bg-content`, `--hover`                       | soft fills (table stripes, hover)       |
| `--accent`, `--md-link`                                             | accents and links                       |
| `--md-code-bg`, `--md-code-inline-bg`                               | code blocks and inline code             |
| `--md-table-header-bg`                                              | table header row                        |
| `--md-selection`, `--md-text-selection`                             | selection                               |

The canvas around the page (set them on `&`):

| Variable                                                   | Used for                                        |
| ---------------------------------------------------------- | ----------------------------------------------- |
| `--mdt-canvas`                                             | the background around the page                  |
| `--mdt-heading`, `--mdt-h2-border`                         | heading colour, the rule under level-2 headings |
| `--mdt-quote-text`, `--mdt-quote-border`, `--mdt-quote-bg` | block quotes                                    |
| `--mdt-code-fence-text`, `--mdt-code-fence-bg`             | fenced code blocks                              |
| `--mdt-inline-code-text`, `--mdt-inline-code-bg`           | inline code                                     |

Elements, under `.doc-editor`: `p`, `h1`–`h6`, `blockquote`, `ul`, `ol`, `li`,
`table`, `th`, `td`, `pre`, `code`, `a`, `img`, `hr`, footnote references
`sup.md-footnote-ref` and footnote definitions `.md-footnote-def`
(`.md-footnote-def-label`, `.md-footnote-def-body`).

## Example

```css
/* name: Legal brief */
& {
  --mdt-canvas: #e9e6df;
}

.doc-page {
  --md-paper-light: #fffdf8;
  --text: #1a1a1a;
}

.doc-editor p {
  font-family: 'Songti SC', 'SimSun', serif;
  text-indent: 2em;
  line-height: 28px;
}

.doc-editor h1,
.doc-editor h2 {
  font-family: 'Heiti SC', 'SimHei', sans-serif;
}
```
