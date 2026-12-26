/// One spelling for argument names, as in Excel: `criteria_range2`, `number1`.
/// Univer's packs mix it with `criteriaRange2`, `Number 1` and `column number`.
export function parameterName(name: string): string {
  return name
    .normalize('NFC')
    .trim()
    .replace(/\.$/, '')
    .replace(/(\p{Ll})(\p{Lu})/gu, '$1_$2')
    .replace(/\s+(?=\d+$)/, '')
    .replace(/\s+/g, '_')
    .toLowerCase()
    .replace('#n/a', '#N/A')
}
