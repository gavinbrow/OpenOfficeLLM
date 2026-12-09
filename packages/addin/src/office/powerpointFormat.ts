// PowerPoint formatting vocabulary — the translation layer between what a model
// says and what Office.js accepts.
//
// Pure: no Office.js calls, so every rule here is unit-testable without a deck.
// It mirrors `wordFormat.ts`, with one important difference: PowerPoint exposes
// far less than Word. There are no named styles, no highlight colour, no
// paragraph spacing or indents, and no bullet-glyph setter. Those gaps are
// reported as `unsupported` rather than silently dropped, because a formatter
// that accepts "line spacing 1.5" and changes nothing teaches the model that the
// request worked while the user sees no change.
//
// Enums are represented as string-literal unions whose members are exactly the
// Office.js enum *values* (PowerPoint's enums are string-valued). That keeps this
// module importable by tests and by `tools.ts` without pulling in Office.js.

import type {
  GeometricShape,
  ShapeGeometry,
  SlideBackgroundFill,
  SlideLayout,
  SlideTextFormatting,
  TextAlignment,
} from '@openofficellm/shared'

// ─── Alignment ───────────────────────────────────────────────────────────

export type PptAlignment = 'Left' | 'Center' | 'Right' | 'Justify'

const ALIGNMENTS: Record<string, TextAlignment> = {
  left: 'left',
  start: 'left',
  center: 'center',
  centre: 'center',
  centered: 'center',
  middle: 'center',
  right: 'right',
  end: 'right',
  justify: 'justify',
  justified: 'justify',
  both: 'justify',
}

/** Resolve a free-text alignment. Shared with the tool parser so a model can
 *  write "centered" and still land on PowerPoint's `Center`. */
export function resolveAlignment(raw: string): TextAlignment | null {
  return (
    ALIGNMENTS[
      raw
        .trim()
        .toLowerCase()
        .replace(/[^a-z]/g, '')
    ] ?? null
  )
}

const PPT_ALIGNMENTS: Record<TextAlignment, PptAlignment> = {
  left: 'Left',
  center: 'Center',
  right: 'Right',
  justify: 'Justify',
}

export function pptAlignment(a: TextAlignment): PptAlignment {
  return PPT_ALIGNMENTS[a]
}

// ─── Colours ─────────────────────────────────────────────────────────────

/** Named HTML colours PowerPoint's setters accept. Anything else must be hex. */
const COLOR_NAMES = new Set([
  'black',
  'white',
  'red',
  'green',
  'blue',
  'yellow',
  'orange',
  'purple',
  'pink',
  'brown',
  'gray',
  'grey',
  'cyan',
  'magenta',
  'lime',
  'navy',
  'teal',
  'olive',
  'maroon',
  'silver',
  'gold',
  'violet',
  'indigo',
  'turquoise',
  'darkblue',
  'darkgreen',
  'darkred',
  'lightblue',
  'lightgreen',
  'lightgray',
  'lightgrey',
])

/**
 * Normalize a colour to what a PowerPoint setter accepts.
 *
 * Models write `C00000` as often as `#C00000`, and the API rejects the bare
 * form, so the missing `#` is added rather than failing the edit on punctuation.
 */
export function resolveColor(raw: string): string | null {
  const trimmed = raw.trim()
  if (!trimmed) return null
  const hex = trimmed.replace(/^#/, '')
  if (/^[0-9a-f]{6}$/i.test(hex)) return `#${hex.toUpperCase()}`
  // #RGB shorthand — PowerPoint wants all six digits.
  if (/^[0-9a-f]{3}$/i.test(hex)) {
    return `#${hex
      .toUpperCase()
      .split('')
      .map((c) => c + c)
      .join('')}`
  }
  const name = trimmed.toLowerCase().replace(/[^a-z]/g, '')
  return COLOR_NAMES.has(name) ? name : null
}

// ─── Slide layouts ───────────────────────────────────────────────────────

export const SLIDE_LAYOUTS: SlideLayout[] = [
  'titleSlide',
  'titleAndContent',
  'sectionHeader',
  'twoContent',
  'comparison',
  'titleOnly',
  'blank',
  'contentWithCaption',
  'pictureWithCaption',
]

/** PowerPoint's `SlideLayoutType` string values. */
export type PptLayoutType =
  | 'Title'
  | 'Text'
  | 'SectionHeader'
  | 'TwoColumnText'
  | 'Comparison'
  | 'TitleOnly'
  | 'Blank'
  | 'ContentWithCaption'
  | 'PictureWithCaption'

/** The layout type each neutral name means. Layouts are resolved against the
 *  deck's own masters, so a localized deck still works: `type` is locale-neutral
 *  even though the layout names PowerPoint shows are not. */
const LAYOUT_TYPES: Record<SlideLayout, PptLayoutType> = {
  titleSlide: 'Title',
  titleAndContent: 'Text',
  sectionHeader: 'SectionHeader',
  twoContent: 'TwoColumnText',
  comparison: 'Comparison',
  titleOnly: 'TitleOnly',
  blank: 'Blank',
  contentWithCaption: 'ContentWithCaption',
  pictureWithCaption: 'PictureWithCaption',
}

const LAYOUT_BY_KEY = new Map<string, SlideLayout>(SLIDE_LAYOUTS.map((l) => [l.toLowerCase(), l]))

/** Names users and models actually type. */
const LAYOUT_ALIASES: Record<string, SlideLayout> = {
  title: 'titleSlide',
  titleslide: 'titleSlide',
  cover: 'titleSlide',
  opening: 'titleSlide',
  titleandcontent: 'titleAndContent',
  titlecontent: 'titleAndContent',
  content: 'titleAndContent',
  body: 'titleAndContent',
  standard: 'titleAndContent',
  section: 'sectionHeader',
  sectionheader: 'sectionHeader',
  divider: 'sectionHeader',
  twocontent: 'twoContent',
  twocolumn: 'twoContent',
  twocolumntext: 'twoContent',
  twocolumns: 'twoContent',
  comparison: 'comparison',
  compare: 'comparison',
  titleonly: 'titleOnly',
  blank: 'blank',
  empty: 'blank',
  contentwithcaption: 'contentWithCaption',
  caption: 'contentWithCaption',
  picturewithcaption: 'pictureWithCaption',
  picture: 'pictureWithCaption',
  image: 'pictureWithCaption',
}

/** Resolve a free-text layout name to the neutral vocabulary. */
export function resolveSlideLayout(raw: string): SlideLayout | null {
  const key = raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z]/g, '')
  return LAYOUT_BY_KEY.get(key) ?? LAYOUT_ALIASES[key] ?? null
}

export function layoutTypeFor(layout: SlideLayout): PptLayoutType {
  return LAYOUT_TYPES[layout]
}

/** True when a layout name from a deck is the one we want, for decks whose
 *  masters were built before `SlideLayout.type` was exposed (or which report
 *  `Custom`). */
export function layoutNameMatches(name: string, wanted: PptLayoutType): boolean {
  const key = name.toLowerCase().replace(/[^a-z]/g, '')
  const alias =
    wanted === 'Text'
      ? ['titleandcontent', 'titlecontent', 'content']
      : wanted === 'Title'
        ? ['title', 'titleslide']
        : wanted === 'TwoColumnText'
          ? ['twocontent', 'twocolumn']
          : wanted === 'TitleOnly'
            ? ['titleonly']
            : wanted === 'Blank'
              ? ['blank']
              : wanted === 'SectionHeader'
                ? ['sectionheader', 'section']
                : wanted === 'Comparison'
                  ? ['comparison']
                  : wanted === 'ContentWithCaption'
                    ? ['contentwithcaption']
                    : wanted === 'PictureWithCaption'
                      ? ['picturewithcaption']
                      : []
  return alias.some((a) => key.includes(a))
}

// ─── Geometric shapes ────────────────────────────────────────────────────

/** PowerPoint's `GeometricShapeType` string values for the neutral subset. */
export type PptGeometricShape =
  | 'Rectangle'
  | 'RoundRectangle'
  | 'Ellipse'
  | 'Triangle'
  | 'RightTriangle'
  | 'Diamond'
  | 'Pentagon'
  | 'Hexagon'
  | 'Chevron'
  | 'Star5'
  | 'RightArrow'
  | 'Heart'
  | 'Cloud'

const GEOMETRIC_SHAPES: Record<Exclude<GeometricShape, 'line'>, PptGeometricShape> = {
  rectangle: 'Rectangle',
  roundedRectangle: 'RoundRectangle',
  ellipse: 'Ellipse',
  triangle: 'Triangle',
  rightTriangle: 'RightTriangle',
  diamond: 'Diamond',
  pentagon: 'Pentagon',
  hexagon: 'Hexagon',
  chevron: 'Chevron',
  star: 'Star5',
  arrow: 'RightArrow',
  heart: 'Heart',
  cloud: 'Cloud',
}

const SHAPE_ALIASES: Record<string, GeometricShape> = {
  rectangle: 'rectangle',
  rect: 'rectangle',
  box: 'rectangle',
  square: 'rectangle',
  roundedrectangle: 'roundedRectangle',
  roundrectangle: 'roundedRectangle',
  roundedbox: 'roundedRectangle',
  ellipse: 'ellipse',
  oval: 'ellipse',
  circle: 'ellipse',
  triangle: 'triangle',
  righttriangle: 'rightTriangle',
  diamond: 'diamond',
  rhombus: 'diamond',
  pentagon: 'pentagon',
  hexagon: 'hexagon',
  chevron: 'chevron',
  arrow: 'arrow',
  rightarrow: 'arrow',
  star: 'star',
  line: 'line',
  heart: 'heart',
  cloud: 'cloud',
}

/**
 * Resolve a shape name the model supplied.
 *
 * `line` is special: PowerPoint adds lines through `addLine`, not
 * `addGeometricShape`, so the adapter branches on the neutral name. Returning
 * `null` lets the caller name the supported vocabulary in its error.
 */
export function resolveGeometricShape(raw: string): GeometricShape | null {
  const key = raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z]/g, '')
  return SHAPE_ALIASES[key] ?? null
}

/** The `addGeometricShape` argument, or null for a line. */
export function geometricShapeType(shape: GeometricShape): PptGeometricShape | null {
  if (shape === 'line') return null
  return GEOMETRIC_SHAPES[shape]
}

export const GEOMETRIC_SHAPE_NAMES: GeometricShape[] = [
  'rectangle',
  'roundedRectangle',
  'ellipse',
  'triangle',
  'rightTriangle',
  'diamond',
  'pentagon',
  'hexagon',
  'chevron',
  'star',
  'arrow',
  'line',
  'heart',
  'cloud',
]

// ─── Geometry ────────────────────────────────────────────────────────────

export const POINTS_PER_INCH = 72

/** Slack for a floating-point inch value a model computed in its head. */
const MAX_INCHES = 100

/**
 * Validate and convert slide geometry.
 *
 * The shared protocol is inches because that is what a human reads on a slide;
 * Office.js is points. Converting in exactly one place is what keeps the two
 * from drifting apart. Omitted fields stay omitted so the API's own default
 * placement applies.
 */
export function resolveGeometry(
  geometry: ShapeGeometry | undefined,
): ResolvedGeometry | { error: string } {
  if (!geometry) return {}
  const out: ResolvedGeometry = {}
  const edges: Array<[keyof ShapeGeometry, 'position' | 'size']> = [
    ['left', 'position'],
    ['top', 'position'],
    ['width', 'size'],
    ['height', 'size'],
  ]
  for (const [key, kind] of edges) {
    const value = geometry[key]
    if (value === undefined) continue
    if (typeof value !== 'number' || !Number.isFinite(value)) {
      return { error: `${key} must be a number of inches.` }
    }
    if (value < 0) return { error: `${key} cannot be negative.` }
    if (value > MAX_INCHES) return { error: `${key} looks too large (${value}in).` }
    if (kind === 'size' && value === 0) return { error: `${key} must be greater than zero.` }
    out[key] = Math.round(value * POINTS_PER_INCH * 100) / 100
  }
  return out
}

/** Geometry converted to Office.js points, omitted fields absent. */
export interface ResolvedGeometry {
  left?: number
  top?: number
  width?: number
  height?: number
}

// ─── Background fills ────────────────────────────────────────────────────

/** PowerPoint's `SlideBackgroundPatternFillType` string values. */
export const BACKGROUND_PATTERNS = [
  'Percent5',
  'Percent10',
  'Percent20',
  'Percent25',
  'Percent30',
  'Percent40',
  'Percent50',
  'Percent60',
  'Percent70',
  'Percent75',
  'Percent80',
  'Percent90',
  'Horizontal',
  'Vertical',
  'LightHorizontal',
  'LightVertical',
  'DarkHorizontal',
  'DarkVertical',
  'NarrowHorizontal',
  'NarrowVertical',
  'DashedHorizontal',
  'DashedVertical',
  'Cross',
  'DownwardDiagonal',
  'UpwardDiagonal',
  'LightDownwardDiagonal',
  'LightUpwardDiagonal',
  'DarkDownwardDiagonal',
  'DarkUpwardDiagonal',
  'WideDownwardDiagonal',
  'WideUpwardDiagonal',
  'DashedDownwardDiagonal',
  'DashedUpwardDiagonal',
  'DiagonalCross',
  'SmallCheckerBoard',
  'LargeCheckerBoard',
  'SmallGrid',
  'LargeGrid',
  'DottedGrid',
  'SmallConfetti',
  'LargeConfetti',
  'HorizontalBrick',
  'DiagonalBrick',
  'SolidDiamond',
  'OutlinedDiamond',
  'DottedDiamond',
  'Plaid',
  'Sphere',
  'Weave',
  'Divot',
  'Shingle',
  'Wave',
  'Trellis',
  'ZigZag',
] as const

export type PptBackgroundPattern = (typeof BACKGROUND_PATTERNS)[number]

const PATTERN_BY_KEY = new Map<string, PptBackgroundPattern>(
  BACKGROUND_PATTERNS.map((p) => [p.toLowerCase(), p]),
)

/** Resolve a pattern name, accepting "percent50", "Percent 50", "50%". */
export function resolvePattern(raw: string): PptBackgroundPattern | null {
  const key = raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '')
  const direct = PATTERN_BY_KEY.get(key)
  if (direct) return direct
  const percent = /^(\d{1,2})%?$/.exec(key)
  if (percent) {
    const candidate = `percent${percent[1]}` as PptBackgroundPattern
    if ((BACKGROUND_PATTERNS as readonly string[]).includes(candidate)) return candidate
  }
  return null
}

/** A validated background fill, still using Office.js enum strings. */
export type ResolvedBackground =
  | { type: 'solid'; color: string }
  /** Gradient stops and angle have no setter in PowerPointApi 1.10 — the API can
   *  only choose the gradient type — so the plan carries an honest note. */
  | { type: 'gradient'; note: string }
  | {
      type: 'pattern'
      pattern: PptBackgroundPattern
      foregroundColor: string
      backgroundColor: string
    }
  | { type: 'picture'; data: string; note: string }

/** Office.js has no gradient-stop API: report it rather than pretending. */
export function resolveBackground(
  fill: SlideBackgroundFill,
): ResolvedBackground | { error: string } {
  switch (fill.type) {
    case 'solid': {
      const color = resolveColor(fill.color)
      if (!color) return { error: `"${fill.color}" is not a colour (use #RRGGBB).` }
      return { type: 'solid', color }
    }
    case 'gradient': {
      if (!Array.isArray(fill.stops) || fill.stops.length < 2) {
        return { error: 'A gradient needs at least two stops.' }
      }
      for (const stop of fill.stops) {
        if (!resolveColor(stop.color)) {
          return { error: `"${stop.color}" is not a colour (use #RRGGBB).` }
        }
        if (typeof stop.position !== 'number' || stop.position < 0 || stop.position > 100) {
          return { error: 'Gradient stop positions are percentages from 0 to 100.' }
        }
      }
      return {
        type: 'gradient',
        note: 'Office.js can only set a linear gradient type — it has no API for stop colours or angle, so the theme gradient was applied',
      }
    }
    case 'pattern': {
      const pattern = resolvePattern(fill.pattern)
      if (!pattern) {
        return {
          error: `Unknown pattern "${fill.pattern}". Use a PowerPoint pattern name such as percent50, horizontal, diagonalBrick, or zigZag.`,
        }
      }
      const foregroundColor = resolveColor(fill.foregroundColor)
      const backgroundColor = resolveColor(fill.backgroundColor)
      if (!foregroundColor || !backgroundColor) {
        return { error: 'Pattern fills need #RRGGBB foregroundColor and backgroundColor.' }
      }
      return { type: 'pattern', pattern, foregroundColor, backgroundColor }
    }
    case 'picture': {
      const data = stripDataUrl(fill.data)
      if (!data || !isProbablyBase64(data)) {
        return { error: 'The picture background needs base64 image data.' }
      }
      return {
        type: 'picture',
        data,
        note: 'the image MIME type is sniffed by PowerPoint, not set explicitly',
      }
    }
    default: {
      const unknown = fill as { type?: string }
      return { error: `Unknown background fill "${String(unknown.type)}".` }
    }
  }
}

/** Tolerate a pasted `data:` URL; the shared contract says not to send one, but
 *  a model that did should not fail the edit over a prefix. */
export function stripDataUrl(data: string): string {
  const comma = data.indexOf(',')
  if (data.startsWith('data:') && comma >= 0) return data.slice(comma + 1)
  return data
}

export function isProbablyBase64(data: string): boolean {
  const trimmed = data.replace(/\s/g, '')
  return trimmed.length > 8 && /^[A-Za-z0-9+/]+={0,2}$/.test(trimmed)
}

// ─── Text formatting ─────────────────────────────────────────────────────

const FONT_KEYS = [
  'bold',
  'italic',
  'underline',
  'strikeThrough',
  'superscript',
  'subscript',
  'allCaps',
  'color',
  'size',
  'fontName',
] as const

const PARAGRAPH_KEYS = ['alignment', 'bullet', 'level'] as const

/** Properties the shared protocol carries but Office.js cannot set. Named so
 *  the error message can say exactly what is missing instead of "unknown". */
const UNSUPPORTED_KEYS = [
  'bulletCharacter',
  'lineSpacing',
  'spaceBefore',
  'spaceAfter',
  'leftIndent',
  'rightIndent',
] as const

export const SLIDE_FORMATTING_KEYS: string[] = [...FONT_KEYS, ...PARAGRAPH_KEYS]

/** Formattings the shared protocol carries but PowerPoint cannot set. Exported
 *  so the adapter can refuse an edit built by an older tool rather than quietly
 *  dropping half of it. */
export const UNSUPPORTED_SLIDE_FORMATTING_KEYS: string[] = [...UNSUPPORTED_KEYS]

const KEY_ALIASES: Record<string, string> = {
  fontsize: 'size',
  fontname: 'fontName',
  fontfamily: 'fontName',
  font: 'fontName',
  typeface: 'fontName',
  fontcolor: 'color',
  textcolor: 'color',
  colour: 'color',
  fontcolour: 'color',
  strike: 'strikeThrough',
  strikethrough: 'strikeThrough',
  linethrough: 'strikeThrough',
  caps: 'allCaps',
  uppercase: 'allCaps',
  align: 'alignment',
  textalign: 'alignment',
  justification: 'alignment',
  bulleted: 'bullet',
  bullets: 'bullet',
  indentlevel: 'level',
  outlinelevel: 'level',
  lineheight: 'lineSpacing',
  spacebefore: 'spaceBefore',
  spaceafter: 'spaceAfter',
  indent: 'leftIndent',
  leftindent: 'leftIndent',
  rightindent: 'rightIndent',
  leftmargin: 'leftIndent',
  rightmargin: 'rightIndent',
  bulletchar: 'bulletCharacter',
  bulletglyph: 'bulletCharacter',
}

function canonicalKey(raw: string): string | null {
  if (SLIDE_FORMATTING_KEYS.includes(raw)) return raw
  if ((UNSUPPORTED_KEYS as readonly string[]).includes(raw)) return raw
  const key = raw.toLowerCase().replace(/[^a-z]/g, '')
  const alias = KEY_ALIASES[key]
  if (alias) return alias
  const exact = [...SLIDE_FORMATTING_KEYS, ...UNSUPPORTED_KEYS].find((k) => k.toLowerCase() === key)
  return exact ?? null
}

/** Models emit `"true"` and `"12"` as often as `true` and `12`. */
function asBoolean(v: unknown): boolean | null {
  if (typeof v === 'boolean') return v
  if (typeof v === 'string') {
    const s = v.trim().toLowerCase()
    if (s === 'true' || s === 'yes' || s === 'on' || s === 'show') return true
    if (s === 'false' || s === 'no' || s === 'off' || s === 'none' || s === 'hide') return false
  }
  return null
}

function asNumber(v: unknown): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null
  if (typeof v === 'string') {
    // "12pt" — strip the unit, which is always points here.
    const n = Number.parseFloat(v.trim())
    return Number.isFinite(n) ? n : null
  }
  return null
}

export interface NormalizedSlideFormatting {
  formatting: SlideTextFormatting
  /** Properties that exist in the protocol but have no PowerPoint setter. */
  unsupported: string[]
  /** Properties this formatter does not know at all. */
  unknown: string[]
  /** Known properties whose value could not be used, with the reason. */
  invalid: string[]
}

/**
 * Turn a raw tool-argument bag into formatting PowerPoint can apply.
 *
 * The distinction between `unsupported` (protocol has it, Office.js does not)
 * and `unknown` (not a formatting property) matters to the model: the first
 * means "ask the user to do it by hand", the second means "stop sending that
 * key". Both are reported; neither is silently dropped.
 */
export function normalizeSlideFormatting(raw: Record<string, unknown>): NormalizedSlideFormatting {
  const formatting: SlideTextFormatting = {}
  const unsupported: string[] = []
  const unknown: string[] = []
  const invalid: string[] = []

  for (const [rawKey, value] of Object.entries(raw)) {
    if (value === undefined) continue
    const key = canonicalKey(rawKey)
    if (!key) {
      unknown.push(rawKey)
      continue
    }

    if ((UNSUPPORTED_KEYS as readonly string[]).includes(key)) {
      unsupported.push(`${key} (PowerPoint's API has no ${key} setter)`)
      continue
    }

    switch (key) {
      case 'bold':
      case 'italic':
      case 'strikeThrough':
      case 'superscript':
      case 'subscript':
      case 'allCaps': {
        const b = asBoolean(value)
        if (b === null) invalid.push(`${rawKey} must be true or false`)
        else formatting[key] = b
        break
      }
      case 'underline': {
        const b = asBoolean(value)
        if (b === null) {
          // PowerPoint has exactly one underline style; a named style is not an
          // error the user needs to see, it is just on.
          if (typeof value === 'string' && value.trim()) formatting.underline = true
          else invalid.push(`${rawKey} must be true or false`)
        } else {
          formatting.underline = b
        }
        break
      }
      case 'color': {
        const c = typeof value === 'string' ? resolveColor(value) : null
        if (!c) invalid.push(`${rawKey}: "${String(value)}" is not a colour (use #RRGGBB)`)
        else formatting.color = c
        break
      }
      case 'size': {
        const n = asNumber(value)
        if (n === null || n <= 0 || n > 1638) invalid.push(`${rawKey} must be a point size`)
        else formatting.size = n
        break
      }
      case 'fontName': {
        if (typeof value !== 'string' || !value.trim())
          invalid.push(`${rawKey} must be a font name`)
        else formatting.fontName = value.trim()
        break
      }
      case 'alignment': {
        const a = typeof value === 'string' ? resolveAlignment(value) : null
        if (!a) invalid.push(`${rawKey} must be left, center, right, or justify`)
        else formatting.alignment = a
        break
      }
      case 'bullet': {
        const b = asBoolean(value)
        if (b === null) invalid.push(`${rawKey} must be true or false`)
        else formatting.bullet = b
        break
      }
      case 'level': {
        const n = asNumber(value)
        if (n === null || n < 0 || n > 8)
          invalid.push(`${rawKey} must be an indent level from 0 to 8`)
        else formatting.level = Math.round(n)
        break
      }
      case 'bulletCharacter':
        // Handled by UNSUPPORTED_KEYS above; retained so the switch is total.
        break
      default:
        unknown.push(rawKey)
    }
  }

  return { formatting, unsupported, unknown, invalid }
}

export function hasAnySlideFormatting(f: SlideTextFormatting): boolean {
  return Object.keys(f).length > 0
}

/** True when the request needs paragraph-level properties, which cost an extra
 *  proxy resolution on some hosts. */
export function needsParagraphProps(f: SlideTextFormatting): boolean {
  return (PARAGRAPH_KEYS as readonly string[]).some(
    (k) => f[k as keyof SlideTextFormatting] !== undefined,
  )
}

/** True when formatting needs PowerPointApi 1.8 (the font attributes the
 *  `ShapeFont` object only grew then). */
export function needsFont18(f: SlideTextFormatting): boolean {
  return (
    f.strikeThrough !== undefined ||
    f.superscript !== undefined ||
    f.subscript !== undefined ||
    f.allCaps !== undefined
  )
}

/** Human-readable rendering, for the proposal card and the tool result. */
export function describeSlideFormatting(f: SlideTextFormatting): string {
  const parts: string[] = []
  if (f.bold !== undefined) parts.push(f.bold ? 'bold' : 'not bold')
  if (f.italic !== undefined) parts.push(f.italic ? 'italic' : 'not italic')
  if (f.underline !== undefined) parts.push(f.underline ? 'underline' : 'no underline')
  if (f.strikeThrough !== undefined)
    parts.push(f.strikeThrough ? 'strikethrough' : 'no strikethrough')
  if (f.superscript) parts.push('superscript')
  if (f.subscript) parts.push('subscript')
  if (f.allCaps !== undefined) parts.push(f.allCaps ? 'all caps' : 'no all caps')
  if (f.fontName) parts.push(`font ${f.fontName}`)
  if (f.size !== undefined) parts.push(`${f.size}pt`)
  if (f.color) parts.push(`colour ${f.color}`)
  if (f.alignment) parts.push(`${f.alignment}-aligned`)
  if (f.bullet !== undefined) parts.push(f.bullet ? 'bulleted' : 'no bullets')
  if (f.level !== undefined) parts.push(`level ${f.level}`)
  return parts.join(', ')
}
