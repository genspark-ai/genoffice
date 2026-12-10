import type { RunOpenType } from '@genoffice/docx-engine'
import { wordKerns } from '../../line-metrics'

/**
 * Where Word's copy of a face keeps its Latin pair kerning, read from the font
 * files Word lays out with (Word for Mac 16.115, Contents/Resources/DFonts:
 * 'kern' table, and GPOS 'kern' feature under the latn script or DFLT):
 *
 * - gpos: a GPOS 'kern' feature. Word kerns it under w:kern in every layout
 *   (Times New Roman 7.00, Calibri, Cambria, Arial, Aptos, Palatino Linotype).
 * - legacy: only a legacy 'kern' table. Word kerns it under w:kern, except
 *   where the run asks for w14 OpenType typography: Word then lays the run out
 *   through its OpenType engine, which kerns from GPOS only. Measured on
 *   Garamond (a manuscript's Word PDFs: 1305 word boxes unkerned under w14 ligatures,
 *   stylistic set 5 and contextual alternates; kerned, 1022 to 276, once only
 *   the w14 elements are taken out) against Times New Roman 7.02, a gpos face
 *   that stays kerned under w14 ligatures (397 to 8 in another manuscript).
 * - none: no kerning data. Word never kerns it, while the same family name on
 *   this system can carry a 'kern' table (macOS Bookman Old Style 13.0), so the
 *   renderer must not kern it either.
 *
 * Families not listed (gpos, or faces Word takes from the system) are
 * 'unlisted' and keep the w:kern rule alone. A family's regular face sets its row; the bold / italic
 * faces that differ are listed per face.
 */
/** unlisted: a gpos face, or one Word takes from the system: w:kern alone decides */
export type WordFaceKerning = 'legacy' | 'none' | 'unlisted'

const NO_KERNING: ReadonlySet<string> = new Set([
  'angsana new',
  'baskerville old face',
  'batang',
  'batangche',
  'book antiqua',
  'bookman old style',
  'bookshelf symbol 7',
  'britannic bold',
  'century gothic',
  'century schoolbook',
  'consolas',
  'cordia new',
  'cordiaupc',
  'david',
  'dengxian',
  'desdemona',
  'dotum',
  'dotumche',
  'edwardian script itc',
  'eurostile',
  'fangsong',
  'gautami',
  'gulim',
  'gulimche',
  'gungsuh',
  'gungsuhche',
  'haettenschweiler',
  'harrington',
  'hggothice',
  'hgmarugothicmpro',
  'hgminchoe',
  'hgpgothice',
  'hgpminchoe',
  'hgpsoeikakugothicub',
  'hgsgothice',
  'hgsminchoe',
  'hgsoeikakugothicub',
  'hgssoeikakugothicub',
  'imprint mt shadow',
  'kaiti',
  'kartika',
  'latha',
  'lucida blackletter',
  'lucida bright',
  'lucida console',
  'lucida fax',
  'lucida sans',
  'lucida sans typewriter',
  'lucida sans unicode',
  'mangal',
  'marlett',
  'microsoft new tai lue',
  'microsoft tai le',
  'microsoft yi baiti',
  'mingliu',
  'mingliu-extb',
  'mingliu_hkscs',
  'mingliu_hkscs-extb',
  'mistral',
  'modern no. 20',
  'monotype corsiva',
  'monotype sorts',
  'ms gothic',
  'ms mincho',
  'ms pgothic',
  'ms pmincho',
  'ms reference specialty',
  'ms ui gothic',
  'mt extra',
  'myanmar text',
  'nsimsun',
  'pmingliu',
  'pmingliu-extb',
  'simhei',
  'simsun',
  'simsun-extb',
  'stencil',
  'sthupo',
  'stliti',
  'stxingkai',
  'stxinwei',
  'stzhongsong',
  'symbol',
  'tunga',
  'webdings',
  'wide latin',
  'wingdings',
  'wingdings 2',
  'wingdings 3',
])

const LEGACY_KERN_TABLE: ReadonlySet<string> = new Set([
  'abadi mt condensed extra bold',
  'abadi mt condensed light',
  'arial rounded mt bold',
  'bauhaus 93',
  'bell mt',
  'bernard mt condensed',
  'braggadocio',
  'calisto mt',
  'century',
  'colonna mt',
  'cooper black',
  'copperplate gothic bold',
  'curlz mt',
  'engravers mt',
  'footlight mt light',
  'franklin gothic book',
  'franklin gothic demi',
  'franklin gothic demi cond',
  'franklin gothic heavy',
  'franklin gothic medium',
  'franklin gothic medium cond',
  'garamond',
  'gill sans mt',
  'gill sans mt condensed',
  'gill sans mt ext condensed bold',
  'gill sans ultra bold',
  'gloucester mt extra condensed',
  'goudy old style',
  'kino mt',
  'malgun gothic',
  'matura mt script capitals',
  'microsoft himalaya',
  'microsoft jhenghei',
  'microsoft yahei',
  'microsoft yahei ui',
  'mongolian baiti',
  'ms reference sans serif',
  'news gothic mt',
  'onyx',
  'perpetua',
  'rockwell',
  'rockwell condensed',
  'rockwell extra bold',
  'segoe ui historic',
  'segoe ui symbol',
  'tahoma',
  'tw cen mt',
  'tw cen mt condensed',
  'tw cen mt condensed extra bold',
  'verdana',
])

/** `family|` plus b / i: a bold / italic face whose kerning differs from its family's regular */
const FACE_KERNING: ReadonlyMap<string, WordFaceKerning> = new Map<string, WordFaceKerning>([
  ['microsoft jhenghei|b', 'none'],
  ['tahoma|b', 'none'],
  ['verdana|bi', 'none'],
  ['verdana|b', 'none'],
  ['verdana|i', 'none'],
])

export function wordFaceKerning(
  face: string | undefined,
  bold = false,
  italic = false,
): WordFaceKerning {
  if (!face) return 'unlisted'
  const family = face.trim().toLowerCase()
  const variant = FACE_KERNING.get(`${family}|${bold ? 'b' : ''}${italic ? 'i' : ''}`)
  if (variant) return variant
  if (NO_KERNING.has(family)) return 'none'
  if (LEGACY_KERN_TABLE.has(family)) return 'legacy'
  return 'unlisted'
}

/** the run asks for Word 2010 OpenType typography (Font > Advanced > OpenType Features) */
export function otfTypographyOn(otf: RunOpenType | undefined): boolean {
  if (!otf) return false
  return (
    (otf.ligatures !== undefined && otf.ligatures.toLowerCase() !== 'none') ||
    (otf.numForm !== undefined && otf.numForm !== 'default') ||
    (otf.numSpacing !== undefined && otf.numSpacing !== 'default') ||
    (otf.stylisticSets?.length ?? 0) > 0 ||
    otf.cntxtAlts === true
  )
}

/**
 * wordKerns for text in `face` (bold / italic picks the face Word draws):
 * off for a face Word's copy cannot kern, and for a legacy-kern face under the
 * w14 typography in effect (pass `otf` only where w14 exists, compat 14 on).
 */
export function wordKernsFace(
  kernHalfPoints: number | undefined,
  sizeHalfPoints: number | undefined,
  face: string | undefined,
  otf: RunOpenType | undefined,
  bold = false,
  italic = false,
): boolean | undefined {
  const on = wordKerns(kernHalfPoints, sizeHalfPoints)
  if (!on) return on
  const kerning = wordFaceKerning(face, bold, italic)
  if (kerning === 'none') return false
  if (kerning === 'legacy' && otfTypographyOn(otf)) return false
  return on
}
