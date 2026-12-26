/**
 * Review > Allow Edit Ranges: what the three inputs under the list (title,
 * range, password) amount to. Add takes them as an entry; OK applies the list,
 * and first takes an entry the user was still filling in.
 */

export interface AllowEditRange {
  readonly name: string
  readonly sqref: string
  /// Plaintext password for a new range; hashed before anything touches disk,
  /// so this is never a stored secret.
  readonly password?: string
  /// Set for a range that carries a password; true together with `locked` only
  /// when the hash is not known to this session (a file's own hash), which is
  /// what makes the row unchangeable here.
  readonly hasPassword?: boolean
  readonly locked?: boolean
}

const RANGE_REF = /^\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?$/

/// The three inputs as they stand.
export interface RangeEntryInputs {
  readonly name: string
  readonly reference: string
  readonly password: string
}

/// What the dialog itself puts into the inputs: the next free title, and when it opens the active
/// cell as the range. After an Add the range starts empty. The password always does.
export interface RangeEntrySeed {
  readonly name: string
  readonly reference: string
}

/// The range the inputs describe, or the input that is wrong and the string that says why.
export type RangeEntryCheck =
  | { readonly kind: 'add'; readonly range: AllowEditRange }
  | {
      readonly kind: 'error'
      readonly field: 'name' | 'reference'
      readonly text: 'dlgRangeNameTaken' | 'dlgRangeRefInvalid'
    }

/// The first title of the form RangeN, counted from the list's length, that the list does not have.
export function nextRangeName(ranges: readonly Pick<AllowEditRange, 'name'>[]): string {
  for (let index = ranges.length + 1; ; index += 1) {
    const candidate = `Range${index}`
    if (!ranges.some((range) => range.name === candidate)) return candidate
  }
}

/// What Add makes of the inputs: a title that the list does not have yet, and one cell or one
/// block of cells. The password is optional.
export function checkRangeEntry(
  inputs: RangeEntryInputs,
  ranges: readonly Pick<AllowEditRange, 'name'>[],
): RangeEntryCheck {
  const name = inputs.name.trim()
  const reference = inputs.reference.trim().toUpperCase()
  const password = inputs.password.trim()
  if (name === '' || ranges.some((range) => range.name === name)) {
    return { kind: 'error', field: 'name', text: 'dlgRangeNameTaken' }
  }
  if (!RANGE_REF.test(reference)) {
    return { kind: 'error', field: 'reference', text: 'dlgRangeRefInvalid' }
  }
  return {
    kind: 'add',
    range: {
      name,
      sqref: reference.replaceAll('$', ''),
      ...(password === '' ? {} : { password }),
    },
  }
}

/**
 * What OK makes of the inputs before it applies the list: nothing, an entry to
 * add first as Add would, or the reason that entry cannot be added.
 *
 * That the inputs are filled does not tell: the dialog fills the title, and at
 * its opening the range, by itself (the seed). An entry is in progress once
 * the user has made something else of them. So nothing is pending
 *  - while the three inputs are as the dialog seeded them, typed over or not;
 *  - when range and password are empty and the title is empty or the seeded
 *    one: an entry that was begun and given up, or none after an Add.
 * Anything else is an entry, and is checked as Add checks it: one that lacks
 * its range or has a title in use is reported, not dropped.
 */
export function pendingRangeEntry(
  inputs: RangeEntryInputs,
  seed: RangeEntrySeed,
  ranges: readonly Pick<AllowEditRange, 'name'>[],
): RangeEntryCheck | { readonly kind: 'none' } {
  const name = inputs.name.trim()
  const reference = inputs.reference.trim().toUpperCase()
  const password = inputs.password.trim()
  const seededName = name === seed.name.trim()
  const asSeeded =
    seededName && reference === seed.reference.trim().toUpperCase() && password === ''
  const givenUp = reference === '' && password === '' && (name === '' || seededName)
  return asSeeded || givenUp ? { kind: 'none' } : checkRangeEntry(inputs, ranges)
}
