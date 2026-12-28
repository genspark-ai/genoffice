/**
 * Whether the Markdown source view folds long lines inside the pane
 * (genoffice#3098). Off by default: hard-wrapped Markdown, tables and code
 * read wrong when the editor re-wraps them, so a reader opts in for files
 * written a paragraph to a line. The flag is kept in markdown-settings.json
 * beside the paper theme, and turning it on changes only how the text is
 * shown — a save still writes the file's own line breaks.
 */
export function normalizeSourceWrap(value: unknown): boolean {
  return value === true
}
