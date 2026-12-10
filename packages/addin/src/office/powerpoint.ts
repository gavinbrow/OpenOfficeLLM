// PowerPoint host adapter (C3).
//
// Same shape as the Word and Excel adapters: one `PowerPoint.run` per operation,
// edits validated in a first pass and mutated in a second, and a single flush so
// the batch is one undo step. PowerPoint's model is shallower than Word's —
// slides hold shapes, shapes hold text frames or tables — and several things the
// other hosts take for granted simply do not exist:
//
//   * No OOXML. Snapshot/restore is text + geometry + font + slide order, best
//     effort.
//   * No speaker notes, animations, transitions, comments, or master/layout
//     editing.
//   * `Slide.moveTo` (1.8) reorders slides, but an insert still only appends, so
//     a slide cannot be created in the middle.
//   * No "add picture". `ShapeFill.setImage` can fill a shape with an image, so
//     `addImage` creates a picture-filled rectangle rather than a native picture.
//   * No gradient-stop or paragraph-spacing API. A gradient request applies a
//     linear gradient type; paragraph spacing is refused with a message rather
//     than applied as a no-op.
//
// Requirement sets are checked at runtime so an older Office gets a clear
// refusal instead of a raw `InvalidArgument`. The mapping for every operation is
// in REQUIREMENTS below, and `POWERPOINT_TOOL_REQUIREMENTS` lets the tool
// catalog hide what this build cannot do.
//
// Addressing: slide and shape indices are zero-based, exactly as the shared
// protocol documents. A shape index is its position in the slide's shape
// collection (z-order), which is why reads print the indices they expect back.

import type {
  ContextScope,
  DocumentContext,
  Edit,
  GeometricShape,
  SlideLayout,
  SlideTextFormatting,
  SlideTextTarget,
  TextTarget,
} from '@openofficellm/shared'
import {
  estimateTokens,
  type ApplyResult,
  type HostAdapter,
  type RenderedImage,
  type SearchHit,
  type SnapshotPayload,
} from '@openofficellm/ui'
import {
  describeSlideFormatting,
  geometricShapeType,
  isProbablyBase64,
  layoutNameMatches,
  layoutTypeFor,
  needsFont18,
  needsParagraphProps,
  POINTS_PER_INCH,
  pptAlignment,
  resolveBackground,
  resolveColor,
  resolveGeometry,
  resolveSlideLayout,
  stripDataUrl,
  type ResolvedBackground,
  type ResolvedGeometry,
} from './powerpointFormat'

/** Past this, the deck is truncated and the model is told to read slides or
 *  search instead. Mirrors Word's full-body limit. */
const FULL_DECK_CHAR_LIMIT = 60_000

/** PowerPoint's own find box refuses a longer needle; so do our scans. */
const MAX_SEARCH_LENGTH = 255

/** More hits than this is a deck-wide change dressed up as a small one. */
const MAX_SEARCH_HITS = 400

/** PowerPoint refuses tables larger than 75 × 75. */
const MAX_TABLE_SIDE = 75

/** Slide dimensions Office accepts. The lower bound keeps a typo ("0.2 inches")
 *  from collapsing the deck; the upper is PowerPoint's own ceiling. */
const MIN_SLIDE_INCHES = 1
const MAX_SLIDE_INCHES = 56

/** A deck larger than this is not worth snapshotting. */
const MAX_SNAPSHOT_SHAPES = 2_000

/** Width, in pixels, of every slide and shape render: large enough for the
 *  model to read a chart's labels, and fixed so a big slide does not become a
 *  multi-megabyte upload. */
const MAX_RENDER_WIDTH = 1280

/** Shape types that expose a TextFrame on builds that predate
 *  `getTextFrameOrNullObject` (1.10). Images, lines and charts do not. */
const TEXT_SHAPE_TYPES = new Set([
  'TextBox',
  'Placeholder',
  'GeometricShape',
  'Callout',
  'Freeform',
])

/** Per-operation requirement set. Kept as data so the catalog and the guards
 *  cannot drift apart. `shapes` reads need 1.3, everything text needs 1.4. */
export const REQUIREMENTS = {
  slides: '1.2',
  shapes: '1.3',
  text: '1.4',
  selection: '1.5',
  tables: '1.8',
  fonts: '1.8',
  slideImage: '1.8',
  tableCells: '1.9',
  background: '1.10',
  altText: '1.10',
  hyperlinks: '1.10',
  duplicate: '1.10',
  level: '1.10',
  shapeImage: '1.10',
  move: '1.8',
  pageSetup: '1.10',
} as const

/** Which tool needs which requirement, for the tool catalog. A read this build
 *  cannot perform is withheld the same way a write is. */
export const POWERPOINT_TOOL_REQUIREMENTS: Record<string, string> = {
  read_image: REQUIREMENTS.slideImage,
  set_shape_text: REQUIREMENTS.text,
  set_table_cell_text: REQUIREMENTS.tables,
  add_slide: REQUIREMENTS.shapes,
  delete_slides: REQUIREMENTS.slides,
  duplicate_slide: REQUIREMENTS.duplicate,
  move_slide: REQUIREMENTS.move,
  set_slide_size: REQUIREMENTS.pageSetup,
  add_text_box: REQUIREMENTS.text,
  add_shape: REQUIREMENTS.text,
  add_image: REQUIREMENTS.tables,
  add_table: REQUIREMENTS.tables,
  format_slide_text: REQUIREMENTS.text,
  delete_shape: REQUIREMENTS.shapes,
  set_slide_background: REQUIREMENTS.background,
  set_alt_text: REQUIREMENTS.altText,
  add_slide_hyperlink: REQUIREMENTS.hyperlinks,
  replace_all: REQUIREMENTS.text,
}

/**
 * Whether this PowerPoint build supports a requirement set.
 *
 * Missing `Office.context.requirements` means we cannot tell — an unknown host,
 * or a unit test — so the answer is "yes" and the operation proceeds to fail, if
 * it must, with Office.js's own error. Reporting "unsupported" when the probe
 * itself is unavailable would hide every tool in a perfectly good pane.
 */
export function supportsPowerPointApi(version: string): boolean {
  try {
    const requirements = (globalThis as { Office?: typeof Office }).Office?.context?.requirements
    if (!requirements || typeof requirements.isSetSupported !== 'function') return true
    return requirements.isSetSupported('PowerPointApi', version)
  } catch {
    return true
  }
}

/** A refusal message for an operation this build cannot perform, or null. */
function requireSet(version: string, what: string): string | null {
  if (supportsPowerPointApi(version)) return null
  return `${what} needs PowerPointApi ${version} or newer. This PowerPoint build is older, so nothing was changed — do it in PowerPoint directly or update Office.`
}

type Resolved<T> = T | { error: string }

function isError<T>(v: Resolved<T>): v is { error: string } {
  return typeof v === 'object' && v !== null && 'error' in v
}

/** An edit whose targets are validated, but whose mutations are only queued when
 *  `apply` runs. Splitting validation from mutation is what lets a rejected
 *  batch leave the deck untouched — PowerPoint flushes queued commands when the
 *  run callback resolves, exactly like Word and Excel. */
interface PlannedEdit {
  summary: string
  apply: () => void | Promise<void>
}

function nowIso(): string {
  return new Date().toISOString()
}

function listSlides(indices: number[]): string {
  if (indices.length === 1) return `slide ${indices[0]}`
  if (indices.length <= 4) return `slides ${indices.join(', ')}`
  return `${indices.length} slides`
}

// ─── Scan ────────────────────────────────────────────────────────────────

/** One table on a slide, with the cell proxies needed to rewrite it. */
interface ScannedTable {
  table: PowerPoint.Table
  rowCount: number
  columnCount: number
  values: string[][]
  /** Row-major top-left cells; null entries are merged-away cells. */
  cells: Array<PowerPoint.TableCell | null>
}

/** One shape, with whatever text representation it has. */
interface ScannedShape {
  index: number
  proxy: PowerPoint.Shape
  name: string
  type: string
  /** Absent for tables, and for shapes with no text frame. */
  range?: PowerPoint.TextRange
  text?: string
  table?: ScannedTable
  /** True when the shape could not be read on this build. */
  unreadable?: boolean
}

interface ScannedSlide {
  index: number
  proxy: PowerPoint.Slide
  shapes: ScannedShape[]
}

/** TextFrame proxy for a shape, or null when the shape has none.
 *
 *  1.10's `getTextFrameOrNullObject` is the only reliable test: on earlier
 *  builds, reading `shape.textFrame` of a table throws (office-js#6906) and so
 *  does a picture. There the type allowlist plus a try/catch is the best that
 *  can be done.
 */
function textFrameOf(shape: PowerPoint.Shape, type: string): PowerPoint.TextFrame | null {
  if (supportsPowerPointApi('1.10')) {
    try {
      return shape.getTextFrameOrNullObject()
    } catch {
      return null
    }
  }
  if (!TEXT_SHAPE_TYPES.has(type)) return null
  try {
    return shape.textFrame
  } catch {
    return null
  }
}

/**
 * Read every shape's text (including table contents) on the requested slides.
 *
 * Loading is batched across the whole deck: types in one sync, text and table
 * values in a second, merged-cell probes in a third. Reading a 40-slide deck is
 * therefore three round trips, not three per slide.
 *
 * The returned proxies stay valid for the rest of the run, which is what lets
 * `formatSlideText` and `replaceAll` reuse the same scan for their mutations.
 */
async function scanDeck(
  context: PowerPoint.RequestContext,
  slides: PowerPoint.Slide[],
  only?: number[],
): Promise<ScannedSlide[]> {
  const indices = only ?? slides.map((_, i) => i)
  const targets = indices.map((i) => slides[i])

  for (const slide of targets) slide.shapes.load('items/type,items/name')
  await context.sync()

  const infos = targets.map((slide, at) => {
    const items = slide.shapes.items
    return {
      index: indices[at],
      slide,
      items,
      types: items.map((s) => String(s.type)),
      names: items.map((s) => String(s.name ?? '')),
    }
  })

  const frames = new Map<PowerPoint.Shape, PowerPoint.TextFrame | null>()
  const tables = new Map<PowerPoint.Shape, PowerPoint.Table>()
  for (const info of infos) {
    info.items.forEach((shape, i) => {
      const type = info.types[i]
      if (type === 'Table') {
        if (!supportsPowerPointApi('1.8')) return
        const table = shape.getTable()
        table.load('rowCount,columnCount,values')
        tables.set(shape, table)
        return
      }
      const frame = textFrameOf(shape, type)
      if (frame) {
        frame.textRange.load('text')
        frames.set(shape, frame)
      }
    })
  }
  await context.sync()

  const scanned: ScannedSlide[] = infos.map((info) => ({
    index: info.index,
    proxy: info.slide,
    shapes: [],
  }))

  infos.forEach((info, at) => {
    const target = scanned[at]
    info.items.forEach((shape, i) => {
      const type = info.types[i]
      const entry: ScannedShape = {
        index: i,
        proxy: shape,
        name: info.names[i],
        type,
      }
      const table = tables.get(shape)
      if (table) {
        const rowCount = table.rowCount ?? 0
        const columnCount = table.columnCount ?? 0
        const values = ((table.values ?? []) as string[][]).map((row) => row.map(String))
        entry.table = { table, rowCount, columnCount, values, cells: [] }
        if (supportsPowerPointApi('1.8')) {
          for (let r = 0; r < rowCount; r++) {
            for (let c = 0; c < columnCount; c++) {
              entry.table.cells.push(table.getCellOrNullObject(r, c))
            }
          }
        }
      } else if (frames.has(shape)) {
        const frame = frames.get(shape)
        if (frame && !frame.isNullObject) {
          entry.range = frame.textRange
          entry.text = String(frame.textRange.text ?? '')
        }
      } else if (type === 'Table') {
        entry.unreadable = true
      }
      target.shapes.push(entry)
    })
  })

  // Resolve merged-cell null objects before anyone tries to write to them.
  const needsCells = scanned.some((s) => s.shapes.some((sh) => (sh.table?.cells.length ?? 0) > 0))
  if (needsCells) {
    await context.sync()
    for (const slide of scanned) {
      for (const shape of slide.shapes) {
        if (!shape.table) continue
        shape.table.cells = shape.table.cells.map((cell) =>
          cell && !cell.isNullObject ? cell : null,
        )
      }
    }
  }

  return scanned
}

/** The title of a scanned slide: the first non-empty line of its first text
 *  shape, or the first row of a leading table, which is what a human would call
 *  the slide's title. */
function slideTitle(slide: ScannedSlide): string {
  for (const shape of slide.shapes) {
    if (shape.text) {
      const line = shape.text
        .replace(/\r\n?/g, '\n')
        .split('\n')
        .map((l) => l.trim())
        .find((l) => l.length > 0)
      if (line) return line.length > 80 ? `${line.slice(0, 77)}…` : line
    }
    if (shape.table) {
      const first = shape.table.values[0]?.filter((v) => v.trim()).join(' · ')
      if (first) return first.length > 80 ? `${first.slice(0, 77)}…` : first
    }
  }
  return '(untitled)'
}

/** Shape types that carry no text but are worth a look, and what a read calls
 *  them. `read_slide` prints them by number so the model knows they exist and
 *  can point `read_image` at them. */
const VISUAL_SHAPE_LABELS: Record<string, string> = {
  Image: 'picture',
  Chart: 'chart',
  Diagram: 'diagram',
  SmartArt: 'SmartArt graphic',
  Graphic: 'graphic',
  Media: 'media',
  Model3D: '3D model',
  Group: 'group',
  Ink: 'ink drawing',
}

/** Render a scanned slide as the numbered text the model reads. */
function renderSlide(slide: ScannedSlide): string {
  const lines = [`Slide ${slide.index}: ${slideTitle(slide)}`]
  for (const shape of slide.shapes) {
    if (shape.table) {
      const { rowCount, columnCount, values } = shape.table
      lines.push(
        `  [shape ${shape.index}] ${shape.name || 'table'} (table ${rowCount}×${columnCount})`,
      )
      for (const row of values) lines.push(`    | ${row.join(' | ')} |`)
      continue
    }
    if (shape.unreadable) {
      lines.push(
        `  [shape ${shape.index}] ${shape.name || shape.type} (table text needs a newer PowerPoint)`,
      )
      continue
    }
    const text = (shape.text ?? '').replace(/\r\n?/g, '\n').replace(/\s+$/, '')
    if (!text.trim()) {
      const label = VISUAL_SHAPE_LABELS[shape.type]
      if (label) lines.push(`  [shape ${shape.index}] ${shape.name || label} (${label})`)
      continue
    }
    lines.push(`  [shape ${shape.index}] ${shape.name || shape.type}:`)
    for (const line of text.split('\n')) lines.push(`    ${line}`)
  }
  return lines.join('\n')
}

function deckOutline(slides: ScannedSlide[]): string {
  return slides.map((s) => `- [slide ${s.index}] ${slideTitle(s)}`).join('\n')
}

// ─── Target resolution ───────────────────────────────────────────────────

function slideAt(
  slides: PowerPoint.Slide[],
  index: unknown,
  verb: string,
): Resolved<PowerPoint.Slide> {
  const n = typeof index === 'number' ? index : Number(index)
  if (!Number.isInteger(n) || n < 0) {
    return { error: `${verb} needs a slide number (zero-based).` }
  }
  if (n >= slides.length) {
    return {
      error: `Slide ${n} does not exist — the deck has ${slides.length} slide${slides.length === 1 ? '' : 's'} (0–${slides.length - 1}). Re-read the deck to get current numbers.`,
    }
  }
  return slides[n]
}

async function shapeAt(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide,
  index: unknown,
  verb: string,
): Promise<Resolved<PowerPoint.Shape>> {
  const n = typeof index === 'number' ? index : Number(index)
  if (!Number.isInteger(n) || n < 0) return { error: `${verb} needs a shape number (zero-based).` }
  const shapes = slide.shapes
  shapes.load('items/type,items/name')
  await context.sync()
  const shape = shapes.items[n]
  if (!shape) {
    return {
      error: `Shape ${n} does not exist on this slide — it has ${shapes.items.length} shape${shapes.items.length === 1 ? '' : 's'} (0–${shapes.items.length - 1}).`,
    }
  }
  return shape
}

/** Resolve a layout name against the deck's own masters. Returns undefined when
 *  the deck has no matching layout, so the caller can name the alternatives. */
async function findLayoutId(
  context: PowerPoint.RequestContext,
  layout: SlideLayout,
): Promise<{ id?: string; available: string[] }> {
  const masters = context.presentation.slideMasters
  masters.load('items')
  await context.sync()
  const collections = masters.items.map((m) => m.layouts)
  const canReadType = supportsPowerPointApi('1.8')
  for (const layouts of collections) {
    layouts.load(canReadType ? 'items/type,items/name' : 'items/name')
  }
  await context.sync()
  const all = collections.flatMap((c) => c.items)
  const wanted = layoutTypeFor(layout)
  if (canReadType) {
    const exact = all.find((l) => String(l.type) === wanted)
    if (exact) return { id: exact.id, available: all.map((l) => l.name) }
  }
  const byName = all.find((l) => layoutNameMatches(String(l.name ?? ''), wanted))
  return { id: byName?.id, available: all.map((l) => l.name) }
}

// ─── Shared text helpers ─────────────────────────────────────────────────

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

function findIndices(
  text: string,
  needle: string,
  matchCase: boolean,
  wholeWord: boolean,
): number[] {
  const flags = matchCase ? 'g' : 'gi'
  const pattern = wholeWord ? `\\b${escapeRegExp(needle)}\\b` : escapeRegExp(needle)
  const re = new RegExp(pattern, flags)
  const out: number[] = []
  let match: RegExpExecArray | null
  while ((match = re.exec(text)) !== null) {
    out.push(match.index)
    if (match[0].length === 0) re.lastIndex++
  }
  return out
}

function replaceLiteral(
  text: string,
  find: string,
  replace: string,
  matchCase: boolean,
  wholeWord: boolean,
): { text: string; count: number } {
  const flags = matchCase ? 'g' : 'gi'
  const pattern = wholeWord ? `\\b${escapeRegExp(find)}\\b` : escapeRegExp(find)
  let count = 0
  const out = text.replace(new RegExp(pattern, flags), () => {
    count++
    return replace
  })
  return { text: out, count }
}

const URL_PATTERN = /^(https?:|mailto:|file:)/i

// ─── Formatting scope ────────────────────────────────────────────────────

/** Everything a formatting or hyperlink edit can act on. */
interface SlideFormatScope {
  ranges: PowerPoint.TextRange[]
  cells: Array<Array<PowerPoint.TableCell | null>>
  label: string
}

function applyFont(font: PowerPoint.ShapeFont, f: SlideTextFormatting): void {
  if (f.bold !== undefined) font.bold = f.bold
  if (f.italic !== undefined) font.italic = f.italic
  // PowerPoint has a single underline; "double" does not exist in the shared
  // vocabulary, so true/false is the whole decision.
  if (f.underline !== undefined) font.underline = f.underline ? 'Single' : 'None'
  if (f.strikeThrough !== undefined) font.strikethrough = f.strikeThrough
  if (f.superscript !== undefined) font.superscript = f.superscript
  if (f.subscript !== undefined) font.subscript = f.subscript
  if (f.allCaps !== undefined) font.allCaps = f.allCaps
  if (f.color !== undefined) font.color = f.color
  if (f.size !== undefined) font.size = f.size
  if (f.fontName !== undefined) font.name = f.fontName
}

function applyParagraph(range: PowerPoint.TextRange, f: SlideTextFormatting): void {
  if (f.alignment !== undefined) {
    range.paragraphFormat.horizontalAlignment = pptAlignment(f.alignment)
  }
  if (f.bullet !== undefined) {
    // The bullet glyph is not settable; visibility is.
    range.paragraphFormat.bulletFormat.visible = f.bullet
  }
  if (f.level !== undefined) {
    range.paragraphFormat.indentLevel = f.level
  }
}

function applyCellFormat(cell: PowerPoint.TableCell, f: SlideTextFormatting): void {
  applyFont(cell.font, f)
  if (f.alignment !== undefined) cell.horizontalAlignment = pptAlignment(f.alignment)
  if (f.level !== undefined) cell.indentLevel = f.level
}

/** Flatten the formatting scope's cells for the tool summary. */
function scopeCellCount(scope: SlideFormatScope): number {
  return scope.cells.reduce((n, row) => n + row.filter(Boolean).length, 0)
}

/** Resolve a `SlideTextTarget` to concrete text ranges and table cells. */
async function resolveFormatScope(
  context: PowerPoint.RequestContext,
  slides: PowerPoint.Slide[],
  target: SlideTextTarget,
): Promise<Resolved<SlideFormatScope>> {
  if (target.kind === 'selection') {
    const guard = requireSet(REQUIREMENTS.selection, 'Reading the selection')
    if (guard) return { error: guard }
    const range = context.presentation.getSelectedTextRangeOrNullObject()
    range.load('text')
    await context.sync()
    if (range.isNullObject || !String(range.text ?? '').trim()) {
      return {
        error: 'Nothing is selected. Select some text on a slide first, or name a slide and shape.',
      }
    }
    return { ranges: [range], cells: [], label: 'the selection' }
  }

  if (target.kind === 'search') {
    const needle = String(target.search ?? '').trim()
    if (!needle) return { error: 'Searching requires some text to look for.' }
    if (needle.length > MAX_SEARCH_LENGTH) {
      return {
        error: `Search text is too long (${needle.length} chars, max ${MAX_SEARCH_LENGTH}).`,
      }
    }
    const scanned = await scanDeck(context, slides)
    const ranges: PowerPoint.TextRange[] = []
    const cells: Array<Array<PowerPoint.TableCell | null>> = []
    let hits = 0
    for (const slide of scanned) {
      for (const shape of slide.shapes) {
        if (shape.range && shape.text !== undefined) {
          const indices = findIndices(
            shape.text,
            needle,
            target.matchCase === true,
            target.wholeWord === true,
          )
          for (const at of indices) {
            ranges.push(shape.range.getSubstring(at, needle.length))
            hits++
            if (target.firstOnly) break
          }
        }
        if (shape.table) {
          const matched: Array<PowerPoint.TableCell | null> = []
          shape.table.values.forEach((row, r) => {
            row.forEach((value, c) => {
              if (!value) return
              if (target.firstOnly && hits > 0) return
              if (
                findIndices(value, needle, target.matchCase === true, target.wholeWord === true)
                  .length === 0
              )
                return
              matched.push(shape.table!.cells[r * shape.table!.columnCount + c] ?? null)
              hits++
            })
          })
          if (matched.length > 0) cells.push(matched)
        }
        if (target.firstOnly && hits > 0) break
      }
      if (target.firstOnly && hits > 0) break
    }
    if (hits === 0) return { error: `No text matching "${needle}" — nothing was changed.` }
    if (hits > MAX_SEARCH_HITS) {
      return {
        error: `"${needle}" matches ${hits} places. Narrow the search, or target a slide if that is really what you mean.`,
      }
    }
    return {
      ranges,
      cells,
      label: `${hits} occurrence${hits === 1 ? '' : 's'} of "${needle}"`,
    }
  }

  const slide = slideAt(slides, target.slide, 'Formatting')
  if (isError(slide)) return slide
  const index = Number(target.slide)
  const scanned = await scanDeck(context, slides, [index])
  const onlyShape = target.kind === 'shape' ? Number(target.shape) : undefined
  const shapes = scanned[0]?.shapes ?? []
  if (
    onlyShape !== undefined &&
    (!Number.isInteger(onlyShape) || onlyShape < 0 || onlyShape >= shapes.length)
  ) {
    return {
      error: `Shape ${onlyShape} does not exist on slide ${index} — the slide has ${shapes.length} shape${shapes.length === 1 ? '' : 's'} (0–${shapes.length - 1}).`,
    }
  }
  const selected = onlyShape === undefined ? shapes : [shapes[onlyShape]]
  const ranges: PowerPoint.TextRange[] = []
  const cells: Array<Array<PowerPoint.TableCell | null>> = []
  for (const shape of selected) {
    if (shape.range) ranges.push(shape.range)
    if (shape.table) {
      const rowCells: Array<PowerPoint.TableCell | null> = []
      for (let r = 0; r < shape.table.rowCount; r++) {
        for (let c = 0; c < shape.table.columnCount; c++) {
          rowCells.push(shape.table.cells[r * shape.table.columnCount + c] ?? null)
        }
      }
      cells.push(rowCells)
    }
  }
  if (ranges.length === 0 && scopeCellCount({ ranges, cells, label: '' }) === 0) {
    return {
      error:
        onlyShape === undefined
          ? `There is no formatted text on slide ${index} to change.`
          : `Shape ${onlyShape} on slide ${index} has no text.`,
    }
  }
  // Table cell fonts are PowerPointApi 1.9; refuse before queueing anything.
  if (
    scopeCellCount({ ranges, cells, label: '' }) > 0 &&
    !supportsPowerPointApi(REQUIREMENTS.tableCells)
  ) {
    return {
      error: `Formatting table text needs PowerPointApi ${REQUIREMENTS.tableCells} or newer on this PowerPoint build.`,
    }
  }
  return {
    ranges,
    cells,
    label:
      onlyShape === undefined
        ? `every text shape on slide ${index}`
        : `shape ${onlyShape} on slide ${index}`,
  }
}

// ─── Adapter ─────────────────────────────────────────────────────────────

export class PowerPointAdapter implements HostAdapter {
  readonly host = 'powerpoint' as const

  async getContext(scope: ContextScope): Promise<DocumentContext> {
    if (scope === 'none') {
      return { host: 'powerpoint', scope, text: '', tokenEstimate: 0 }
    }

    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const all = slides.items

      if (all.length === 0) {
        return {
          host: 'powerpoint' as const,
          scope,
          text: '',
          outline: '',
          tokenEstimate: 0,
        }
      }

      if (scope === 'selection' || scope === 'paragraph') {
        const selection = await readSelection(context)
        if (selection) {
          return {
            host: 'powerpoint' as const,
            scope: 'selection',
            text: selection,
            tokenEstimate: estimateTokens(selection),
          }
        }
        // Nothing highlighted: answer about the slide the user is on, which is
        // the PowerPoint equivalent of Word falling back to the document.
        const index = await currentSlideIndex(context, all)
        const scanned = await scanDeck(context, all)
        const text = scanned[index] ? renderSlide(scanned[index]) : ''
        const outline = deckOutline(scanned)
        return {
          host: 'powerpoint' as const,
          scope: 'slide',
          text,
          outline: outline || undefined,
          tokenEstimate: estimateTokens(text + outline),
        }
      }

      const scanned = await scanDeck(context, all)
      const outline = deckOutline(scanned)

      if (scope === 'presentation' || scope === 'document') {
        let text = scanned.map(renderSlide).join('\n\n')
        if (text.length > FULL_DECK_CHAR_LIMIT) {
          text =
            text.slice(0, FULL_DECK_CHAR_LIMIT) +
            '\n\n[deck truncated — read individual slides or use search_document to find specific text]'
        }
        return {
          host: 'powerpoint' as const,
          scope: 'presentation',
          text,
          outline: outline || undefined,
          tokenEstimate: estimateTokens(text + outline),
        }
      }

      // 'slide' (and any unknown scope): the slide the user is on.
      const index = await currentSlideIndex(context, all)
      const text = scanned[index] ? renderSlide(scanned[index]) : ''
      return {
        host: 'powerpoint' as const,
        scope: 'slide',
        text,
        outline: outline || undefined,
        tokenEstimate: estimateTokens(text + outline),
      }
    })
  }

  async applyEdits(edits: Edit[]): Promise<ApplyResult> {
    if (edits.length === 0) return { ok: true, summary: 'No changes to apply.' }

    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const all = slides.items

      // Pass 1 — resolve and validate every edit with reads only. PowerPoint
      // flushes queued commands when the run callback resolves, so refusing an
      // edit after mutating earlier ones would still commit them.
      //
      // Indices are interpreted against the deck as it was when the batch
      // started. A batch that both adds a slide and addresses the added slide by
      // its future index is refused rather than guessed at.
      const plans: PlannedEdit[] = []
      for (const edit of edits) {
        const planned = await planOne(context, all, edit)
        if (isError(planned)) return { ok: false, summary: planned.error }
        plans.push(planned)
      }

      // Pass 2 — queue every mutation and flush once so the batch is one undo
      // record. Only the structural operations that need to observe a new object
      // (addSlide, restore) sync internally.
      const applied: string[] = []
      for (const plan of plans) {
        await plan.apply()
        applied.push(plan.summary)
      }
      await context.sync()
      return { ok: true, summary: `Applied: ${applied.join('; ')}.` }
    })
  }

  /**
   * Best-effort snapshot: per-slide shape text (and table values), geometry, the
   * font/paragraph properties Office.js can read, and the deck's slide order.
   *
   * PowerPoint gives an add-in no OOXML, no picture bytes, and no way to
   * enumerate everything a shape carries, so this is deliberately partial:
   * restore puts text, table values, geometry, font and paragraph alignment /
   * bullet / level back, restores the slide order (via `moveTo`, 1.8), and
   * deletes slides and shapes the run appended, but it
   * cannot bring back a deleted shape or slide, and cannot restore table-cell
   * formatting, underline styles beyond single/none, fills, lines, images,
   * hyperlinks, alt text, backgrounds, z-order, or layout changes. The pane's
   * "Revert run" wiring is host-agnostic; this is the honest ceiling.
   */
  async snapshot(): Promise<SnapshotPayload> {
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const all = slides.items
      const scanned = await scanDeck(context, all)
      const shapeCount = scanned.reduce((n, s) => n + s.shapes.length, 0)

      // Geometry and formatting are loaded in one extra pass against the proxies
      // the scan already produced.
      const canReadFont = supportsPowerPointApi(REQUIREMENTS.text)
      const canReadFont18 = supportsPowerPointApi(REQUIREMENTS.fonts)
      const canReadLevel = supportsPowerPointApi(REQUIREMENTS.level)
      if (shapeCount <= MAX_SNAPSHOT_SHAPES) {
        for (const slide of scanned) {
          for (const shape of slide.shapes) {
            if (canReadFont) shape.proxy.load('left,top,width,height')
            if (shape.range) {
              const font = canReadFont18
                ? 'font/bold,font/italic,font/underline,font/color,font/size,font/name,font/strikethrough,font/superscript,font/subscript,font/allCaps'
                : 'font/bold,font/italic,font/underline,font/color,font/size,font/name'
              const paragraph = canReadLevel
                ? 'paragraphFormat/horizontalAlignment,paragraphFormat/indentLevel,paragraphFormat/bulletFormat/visible'
                : 'paragraphFormat/horizontalAlignment,paragraphFormat/bulletFormat/visible'
              shape.range.load(`${font},${paragraph}`)
            }
          }
        }
        await context.sync()
      }

      const saved = scanned.map((slide) => ({
        index: slide.index,
        id: slide.proxy.id,
        shapes: slide.shapes.map((shape) => {
          const range = shape.range
          return {
            index: shape.index,
            type: shape.type,
            text: shape.text ?? null,
            table: shape.table
              ? {
                  rowCount: shape.table.rowCount,
                  columnCount: shape.table.columnCount,
                  values: shape.table.values,
                }
              : undefined,
            left: canReadFont ? shape.proxy.left : undefined,
            top: canReadFont ? shape.proxy.top : undefined,
            width: canReadFont ? shape.proxy.width : undefined,
            height: canReadFont ? shape.proxy.height : undefined,
            font:
              range && canReadFont
                ? {
                    bold: range.font.bold,
                    italic: range.font.italic,
                    underline: range.font.underline,
                    color: range.font.color,
                    size: range.font.size,
                    name: range.font.name,
                    strikethrough: canReadFont18 ? range.font.strikethrough : undefined,
                    superscript: canReadFont18 ? range.font.superscript : undefined,
                    subscript: canReadFont18 ? range.font.subscript : undefined,
                    allCaps: canReadFont18 ? range.font.allCaps : undefined,
                  }
                : undefined,
            alignment: range ? range.paragraphFormat.horizontalAlignment : undefined,
            level: range && canReadLevel ? range.paragraphFormat.indentLevel : undefined,
            bullet: range ? range.paragraphFormat.bulletFormat.visible : undefined,
          }
        }),
      }))

      const data = {
        kind: 'slides' as const,
        shapeCount,
        /** Deck order at snapshot time, by slide id. Restoring `slides` text by
         *  id is not enough — a run that reordered slides leaves every id in
         *  place but in the wrong position. */
        order: saved.map((slide) => slide.id),
        slides: saved,
      }
      return {
        id: `snap_${Date.now().toString(36)}`,
        host: 'powerpoint' as const,
        createdAt: nowIso(),
        sizeBytes: JSON.stringify(data).length,
        data,
      }
    })
  }

  async restore(snapshot: SnapshotPayload): Promise<void> {
    const data = snapshot.data as SnapshotSlidesData
    if (data?.kind !== 'slides' || !Array.isArray(data.slides)) {
      throw new Error('This snapshot cannot be restored.')
    }
    if (data.shapeCount > MAX_SNAPSHOT_SHAPES) {
      throw new Error(
        'This deck was too large to snapshot fully, so the run cannot be reverted automatically. Use Ctrl+Z.',
      )
    }

    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const current = slides.items

      // Slides are matched by id, not index: `duplicateSlide` inserts a copy
      // *before* later slides, so index-based restore would write one slide's
      // text onto another and then delete the original. Anything whose id is not
      // in the snapshot is the run's work — restoring means putting the deck
      // back. (A slide the run deleted has no id present and cannot be rebuilt:
      // PowerPoint exposes no way to recreate a slide's exact contents.)
      const savedIds = new Set(data.slides.map((s) => s.id))
      for (let i = current.length - 1; i >= 0; i--) {
        if (!savedIds.has(current[i].id)) current[i].delete()
      }

      // Flush the deletions before reordering: `moveTo` positions are computed
      // against the live collection, which still contains the run's slides until
      // a sync.
      await context.sync()

      // Restore the slide ORDER the snapshot captured. `moveTo` (1.8) takes the
      // final zero-based index and shifts the slides in between, so replaying
      // the saved order left to right reconstructs it. On a build without 1.8
      // the text restore still runs; only the order is left as the run left it.
      const savedOrder = (data.order ?? data.slides.map((s) => s.id)).filter((id) =>
        savedIds.has(id),
      )
      if (supportsPowerPointApi(REQUIREMENTS.move) && savedOrder.length > 1) {
        slides.load('items/id')
        await context.sync()
        const live = slides.items
        const byId = new Map(live.map((slide) => [slide.id, slide]))
        // Simulate each move locally so the queued targets match what PowerPoint
        // will compute as it applies them in order.
        const working = live.map((slide) => slide.id)
        for (let i = 0; i < savedOrder.length; i++) {
          const id = savedOrder[i]
          const from = working.indexOf(id)
          if (from < 0 || from === i) continue
          const slide = byId.get(id)
          if (!slide) continue
          slide.moveTo(i)
          working.splice(from, 1)
          working.splice(i, 0, id)
        }
        await context.sync()
      }

      // Re-read after any reorder so shape restore addresses the final order.
      slides.load('items/id')
      await context.sync()
      const ordered = slides.items

      const canText = supportsPowerPointApi(REQUIREMENTS.text)
      const canFont18 = supportsPowerPointApi(REQUIREMENTS.fonts)
      const canLevel = supportsPowerPointApi(REQUIREMENTS.level)

      for (const savedSlide of data.slides) {
        const slide = ordered.find((s) => s.id === savedSlide.id)
        if (!slide) continue // the run deleted it; there is no way to recreate a slide's contents
        const shapes = slide.shapes
        shapes.load('items/type')
        await context.sync()
        const items = shapes.items
        // Remove shapes the run appended. Deleting from the end keeps every
        // lower index pointing at the shape it did before.
        for (let i = items.length - 1; i >= savedSlide.shapes.length; i--) items[i].delete()

        savedSlide.shapes.forEach((saved, i) => {
          const shape = items[i]
          if (!shape) return
          if (canText) {
            if (saved.left !== undefined) shape.left = saved.left
            if (saved.top !== undefined) shape.top = saved.top
            if (saved.width !== undefined) shape.width = saved.width
            if (saved.height !== undefined) shape.height = saved.height
          }
          if (saved.table) {
            if (!supportsPowerPointApi(REQUIREMENTS.tables)) return
            const table = shape.getTable()
            saved.table.values.forEach((row, r) => {
              row.forEach((value, c) => {
                // Empty strings are the values of merged-away cells as well as
                // genuinely blank ones; writing those can hit a null cell.
                if (value === '') return
                const cell = table.getCellOrNullObject(r, c)
                cell.text = value
              })
            })
            return
          }
          if (!canText || saved.text === null) return
          const type = String(shape.type)
          const frame = textFrameOf(shape, type)
          if (!frame) return
          frame.textRange.text = saved.text
          if (saved.font) {
            const font = frame.textRange.font
            if (saved.font.bold !== null && saved.font.bold !== undefined)
              font.bold = saved.font.bold
            if (saved.font.italic !== null && saved.font.italic !== undefined)
              font.italic = saved.font.italic
            if (saved.font.underline !== null && saved.font.underline !== undefined) {
              font.underline = saved.font.underline === 'None' ? 'None' : 'Single'
            }
            if (saved.font.color !== null && saved.font.color !== undefined)
              font.color = saved.font.color
            if (saved.font.size !== null && saved.font.size !== undefined)
              font.size = saved.font.size
            if (saved.font.name !== null && saved.font.name !== undefined)
              font.name = saved.font.name
            if (canFont18) {
              if (saved.font.strikethrough !== null && saved.font.strikethrough !== undefined) {
                font.strikethrough = saved.font.strikethrough
              }
              if (saved.font.superscript !== null && saved.font.superscript !== undefined) {
                font.superscript = saved.font.superscript
              }
              if (saved.font.subscript !== null && saved.font.subscript !== undefined) {
                font.subscript = saved.font.subscript
              }
              if (saved.font.allCaps !== null && saved.font.allCaps !== undefined) {
                font.allCaps = saved.font.allCaps
              }
            }
          }
          if (saved.alignment) {
            frame.textRange.paragraphFormat.horizontalAlignment = saved.alignment as
              'Left' | 'Center' | 'Right' | 'Justify'
          }
          if (saved.bullet !== null && saved.bullet !== undefined) {
            frame.textRange.paragraphFormat.bulletFormat.visible = saved.bullet
          }
          if (!canLevel || saved.level === undefined || saved.level === null) return
          frame.textRange.paragraphFormat.indentLevel = saved.level
        })
      }
      await context.sync()
    })
  }

  async search(query: string, limit = 20): Promise<SearchHit[]> {
    if (!query.trim()) return []
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const scanned = await scanDeck(context, slides.items)
      const needle = query.toLowerCase()
      const hits: SearchHit[] = []
      for (const slide of scanned) {
        for (const shape of slide.shapes) {
          if (hits.length >= limit) return hits
          const base = `slide ${slide.index}, shape ${shape.index}`
          if (shape.table) {
            shape.table.values.forEach((row, r) => {
              row.forEach((value, c) => {
                if (hits.length >= limit || !value) return
                if (value.toLowerCase().includes(needle)) {
                  hits.push({
                    location: `${base} (cell ${r + 1},${c + 1})`,
                    text: value.slice(0, 300),
                  })
                }
              })
            })
            continue
          }
          const text = shape.text ?? ''
          if (text.toLowerCase().includes(needle)) {
            const at = text.toLowerCase().indexOf(needle)
            const from = Math.max(0, at - 80)
            hits.push({ location: base, text: text.slice(from, from + 400) })
          }
        }
      }
      return hits
    })
  }

  /**
   * Report the font and paragraph formatting in force on a target.
   *
   * The host-neutral contract takes a `TextTarget`, so PowerPoint reuses it with
   * its own addressing: `paragraphs: [slide]` means a whole slide,
   * `paragraphs: [slide, shape]` means one shape, `selection` is the selected
   * text, and `search` resolves to the first matching text frame. That keeps the
   * adapter contract exactly as the other hosts implement it while still letting
   * the model point at a slide and shape.
   */
  async readFormatting(target: TextTarget): Promise<string> {
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const all = slides.items
      if (all.length === 0) return 'The presentation has no slides.'

      const fontProps = supportsPowerPointApi(REQUIREMENTS.fonts)
        ? 'bold,italic,underline,color,size,name,strikethrough,superscript,subscript,allCaps'
        : 'bold,italic,underline,color,size,name'
      const levelProps = supportsPowerPointApi(REQUIREMENTS.level) ? ',indentLevel' : ''

      if (target.kind === 'selection') {
        const guard = requireSet(REQUIREMENTS.selection, 'Reading the selection')
        if (guard) return guard
        const range = context.presentation.getSelectedTextRangeOrNullObject()
        range.load(
          `text,font/${fontProps},paragraphFormat/horizontalAlignment,paragraphFormat/bulletFormat/visible${levelProps}`,
        )
        await context.sync()
        if (range.isNullObject) return 'Nothing is selected.'
        return reportRange(range, 'the selection')
      }

      if (target.kind === 'search') {
        const needle = String(target.search ?? '').trim()
        if (!needle) return 'Searching requires some text to look for.'
        const scanned = await scanDeck(context, all)
        for (const slide of scanned) {
          for (const shape of slide.shapes) {
            if (shape.table) {
              if (
                shape.table.values.some((row) =>
                  row.some((v) => v.toLowerCase().includes(needle.toLowerCase())),
                )
              ) {
                return `Target: slide ${slide.index}, shape ${shape.index} (a table)\nPowerPoint keeps table text formatting per cell; use read_slide to see its values.`
              }
              continue
            }
            if ((shape.text ?? '').toLowerCase().includes(needle.toLowerCase()) && shape.range) {
              shape.range.load(
                `text,font/${fontProps},paragraphFormat/horizontalAlignment,paragraphFormat/bulletFormat/visible${levelProps}`,
              )
              await context.sync()
              return reportRange(shape.range, `slide ${slide.index}, shape ${shape.index}`)
            }
          }
        }
        return `No text matching "${needle}".`
      }

      const indices = target.kind === 'paragraphs' ? (target.paragraphs ?? []) : []
      const slideIndex =
        target.kind === 'document' ? await currentSlideIndex(context, all) : (indices[0] ?? 0)
      const slide = all[slideIndex]
      if (!slide && target.kind === 'document') return 'There is no current slide to read.'
      if (!slide) return `Slide ${slideIndex} does not exist — the deck has ${all.length}.`
      const shapeIndex = indices.length > 1 ? indices[1] : undefined
      const scanned = await scanDeck(context, all, [slideIndex])
      const shapes = scanned[0]?.shapes ?? []
      const shape = shapeIndex === undefined ? shapes.find((s) => s.range) : shapes[shapeIndex]
      if (!shape) {
        return shapeIndex === undefined
          ? `There is no text on slide ${slideIndex}.`
          : `Shape ${shapeIndex} does not exist on slide ${slideIndex}.`
      }
      if (shape.table) {
        return `Target: slide ${slideIndex}, shape ${shapeIndex} (a table ${shape.table.rowCount}×${shape.table.columnCount})\nPowerPoint keeps table text formatting per cell, so there is no single font to report.`
      }
      if (!shape.range) return `Shape ${shapeIndex} on slide ${slideIndex} has no text.`
      shape.range.load(
        `text,font/${fontProps},paragraphFormat/horizontalAlignment,paragraphFormat/bulletFormat/visible${levelProps}`,
      )
      await context.sync()
      return reportRange(shape.range, `slide ${slideIndex}, shape ${shape.index}`)
    })
  }

  /**
   * Render a slide, or one shape on it, to a PNG image.
   *
   * `Slide.getImageAsBase64` arrived in PowerPointApi 1.8 and the shape
   * equivalent in 1.10, so each is checked before it is called: an older build
   * gets the same clear refusal as every other gated operation, not a raw
   * `InvalidArgument`. With no slide number the render is of the slide the
   * user is on, which is what "look at this slide" means.
   *
   * Throws on failure rather than returning a message; the caller turns a
   * throw into an error result.
   */
  async renderImage(target: { slide?: number; shape?: number }): Promise<RenderedImage> {
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides
      slides.load('items/id')
      await context.sync()
      const all = slides.items
      if (all.length === 0) throw new Error('The presentation has no slides.')

      let slide: PowerPoint.Slide
      if (target.slide !== undefined) {
        const found = slideAt(all, target.slide, 'Rendering')
        if (isError(found)) throw new Error(found.error)
        slide = found
      } else {
        slide = all[await currentSlideIndex(context, all)]
      }

      let result: OfficeExtension.ClientResult<string>
      if (target.shape !== undefined) {
        const guard = requireSet(REQUIREMENTS.shapeImage, 'Rendering a shape')
        if (guard) throw new Error(guard)
        const shape = await shapeAt(context, slide, target.shape, 'Rendering')
        if (isError(shape)) throw new Error(shape.error)
        result = shape.getImageAsBase64({ width: MAX_RENDER_WIDTH })
      } else {
        const guard = requireSet(REQUIREMENTS.slideImage, 'Rendering a slide')
        if (guard) throw new Error(guard)
        result = slide.getImageAsBase64({ width: MAX_RENDER_WIDTH })
      }
      await context.sync()
      return { data: result.value, mimeType: 'image/png' }
    })
  }
}

// ─── Read helpers ────────────────────────────────────────────────────────

/** The selected text, or null when nothing is highlighted. */
async function readSelection(context: PowerPoint.RequestContext): Promise<string | null> {
  if (supportsPowerPointApi(REQUIREMENTS.selection)) {
    try {
      const range = context.presentation.getSelectedTextRangeOrNullObject()
      range.load('text')
      await context.sync()
      if (!range.isNullObject) {
        const text = String(range.text ?? '').trim()
        if (text) return text
      }
      return null
    } catch {
      // Fall through to the Common API, which answers "what is selected" on
      // builds that predate the PowerPoint-specific selection methods.
    }
  }
  return commonApiSelection()
}

/**
 * The old Common API fallback for the selection.
 *
 * `Office.context.document.getSelectedDataAsync` reports the selected text in
 * PowerPoint on every build that has the Common API at all. It cannot tell us
 * which slide the selection is on, which is why the caller falls back to the
 * current slide when this returns nothing.
 */
function commonApiSelection(): Promise<string | null> {
  try {
    const doc = (globalThis as { Office?: typeof Office }).Office?.context?.document
    if (!doc || typeof doc.getSelectedDataAsync !== 'function') return Promise.resolve(null)
    return new Promise((resolve) => {
      try {
        // `CoercionType.Text` is the normal spelling; the string fallback keeps
        // this working in a bare test environment that only stubs the document.
        const office = (globalThis as { Office?: typeof Office }).Office
        const coercion = (office?.CoercionType?.Text ?? 'text') as Office.CoercionType
        doc.getSelectedDataAsync(coercion, (result: Office.AsyncResult<string>) => {
          const ok = String(result?.status ?? '').toLowerCase() === 'succeeded'
          const value = ok ? String(result.value ?? '').trim() : ''
          resolve(value || null)
        })
      } catch {
        resolve(null)
      }
    })
  } catch {
    return Promise.resolve(null)
  }
}

/** Zero-based index of the slide the user is on, or 0 when the build cannot say. */
async function currentSlideIndex(
  context: PowerPoint.RequestContext,
  slides: PowerPoint.Slide[],
): Promise<number> {
  if (!supportsPowerPointApi(REQUIREMENTS.selection) || slides.length === 0) return 0
  try {
    const selected = context.presentation.getSelectedSlides()
    selected.load('items/id')
    await context.sync()
    const id = selected.items[0]?.id
    if (!id) return 0
    const at = slides.findIndex((slide) => slide.id === id)
    return at >= 0 ? at : 0
  } catch {
    return 0
  }
}

function reportRange(range: PowerPoint.TextRange, label: string): string {
  const font = range.font
  const paragraph = range.paragraphFormat
  const lines = [
    `Target: ${label}`,
    `Text: ${JSON.stringify(String(range.text ?? '').slice(0, 120))}`,
    `Font: ${font.name ?? '(inherited)'} ${font.size ?? '?'}pt`,
    `Bold: ${String(font.bold)}  Italic: ${String(font.italic)}  Underline: ${String(font.underline)}`,
    `Colour: ${font.color ?? '(inherited)'}`,
  ]
  // These properties only exist from 1.8, so reading them on an older build
  // would return undefined rather than a value — say so instead of printing it.
  if (supportsPowerPointApi(REQUIREMENTS.fonts)) {
    lines.push(
      `Strikethrough: ${String(font.strikethrough)}  Superscript: ${String(font.superscript)}  Subscript: ${String(font.subscript)}  All caps: ${String(font.allCaps)}`,
    )
  }
  lines.push(
    `Alignment: ${String(paragraph.horizontalAlignment ?? '(inherited)')}  Bullet: ${String(paragraph.bulletFormat.visible)}`,
  )
  if (supportsPowerPointApi(REQUIREMENTS.level)) {
    lines.push(`Indent level: ${String(paragraph.indentLevel)}`)
  }
  return lines.join('\n')
}

// ─── Edit planning ───────────────────────────────────────────────────────

/** Table values padded to a rectangle, or an error naming the actual problem. */
function tableGrid(
  rows: string[][],
): { grid: string[][]; rowCount: number; columnCount: number } | { error: string } {
  const clean = rows.filter((r) => Array.isArray(r))
  if (clean.length === 0) return { error: 'A table needs at least one row.' }
  const columnCount = Math.max(...clean.map((r) => r.length))
  if (columnCount === 0) return { error: 'A table needs at least one column.' }
  if (clean.length > MAX_TABLE_SIDE || columnCount > MAX_TABLE_SIDE) {
    return {
      error: `PowerPoint tables are limited to ${MAX_TABLE_SIDE} rows and columns (asked for ${clean.length}×${columnCount}).`,
    }
  }
  const grid = clean.map((r) => Array.from({ length: columnCount }, (_, i) => String(r[i] ?? '')))
  return { grid, rowCount: grid.length, columnCount }
}

/** Default placement for an image when the caller did not say where to put it:
 *  one inch in, four by three inches — visible without covering the title. */
const DEFAULT_IMAGE: ResolvedGeometry = { left: 72, top: 72, width: 288, height: 216 }

/**
 * Validate one edit and capture what applying it will do.
 *
 * This function may read and sync, but must never queue a mutation: the caller
 * validates every edit in the batch first, so refusing one leaves the deck
 * untouched. The caller owns the trailing sync that flushes the batch.
 */
async function planOne(
  context: PowerPoint.RequestContext,
  slides: PowerPoint.Slide[],
  edit: Edit,
): Promise<Resolved<PlannedEdit>> {
  switch (edit.kind) {
    case 'setShapeText': {
      const guard = requireSet(REQUIREMENTS.text, 'Setting shape text')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'setShapeText')
      if (isError(slide)) return slide
      const shape = await shapeAt(context, slide, edit.shape, 'setShapeText')
      if (isError(shape)) return shape
      const type = String(shape.type)
      if (type === 'Table') {
        return {
          error: `Shape ${edit.shape} on slide ${edit.slide} is a table. PowerPoint edits table cells through the table object, and this edit only rewrites a text frame — use add_table to replace the table, or change the cells in PowerPoint.`,
        }
      }
      const frame = textFrameOf(shape, type)
      if (!frame) {
        return {
          error: `Shape ${edit.shape} on slide ${edit.slide} is a ${type.toLowerCase()} and has no text.`,
        }
      }
      await context.sync()
      if (frame.isNullObject) {
        return { error: `Shape ${edit.shape} on slide ${edit.slide} has no text frame.` }
      }
      return {
        summary: `set the text of shape ${edit.shape} on slide ${edit.slide}`,
        apply: () => {
          frame.textRange.text = edit.text
        },
      }
    }

    case 'setTableCellText': {
      const guard = requireSet(REQUIREMENTS.tables, 'Editing table text')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'setTableCellText')
      if (isError(slide)) return slide
      const shape = await shapeAt(context, slide, edit.shape, 'setTableCellText')
      if (isError(shape)) return shape
      if (String(shape.type) !== 'Table') {
        return {
          error: `Shape ${edit.shape} on slide ${edit.slide} is not a table, so it has no cells. Use set_shape_text for a text frame, or add_table to insert a table.`,
        }
      }
      const table = shape.getTable()
      table.load('rowCount,columnCount')
      await context.sync()
      const rowCount = table.rowCount ?? 0
      const columnCount = table.columnCount ?? 0
      const row = Number(edit.row)
      const col = Number(edit.col)
      if (!Number.isInteger(row) || row < 0 || row >= rowCount) {
        return {
          error: `Row ${String(edit.row)} does not exist — the table on slide ${edit.slide}, shape ${edit.shape} has ${rowCount} row${rowCount === 1 ? '' : 's'} (0–${rowCount - 1}).`,
        }
      }
      if (!Number.isInteger(col) || col < 0 || col >= columnCount) {
        return {
          error: `Column ${String(edit.col)} does not exist — the table on slide ${edit.slide}, shape ${edit.shape} has ${columnCount} column${columnCount === 1 ? '' : 's'} (0–${columnCount - 1}).`,
        }
      }
      const cell = table.getCellOrNullObject(row, col)
      await context.sync()
      if (cell.isNullObject) {
        return {
          error: `Cell ${row},${col} on slide ${edit.slide}, shape ${edit.shape} is part of a merged area or cannot be written. Edit the top-left cell of the merged area instead.`,
        }
      }
      return {
        summary: `set cell ${row},${col} of the table on slide ${edit.slide}`,
        apply: () => {
          cell.text = edit.text
        },
      }
    }

    case 'addSlide': {
      const guard = requireSet(REQUIREMENTS.shapes, 'Adding a slide')
      if (guard) return { error: guard }
      let layoutId: string | undefined
      if (edit.layout) {
        const layout = resolveSlideLayout(String(edit.layout))
        if (!layout) {
          return {
            error: `Unknown layout "${String(edit.layout)}". Use titleSlide, titleAndContent, sectionHeader, twoContent, comparison, titleOnly, blank, contentWithCaption, or pictureWithCaption.`,
          }
        }
        const found = await findLayoutId(context, layout)
        if (!found.id) {
          return {
            error: `This deck has no ${layout} layout. Available layouts: ${found.available.join(', ') || '(none)'}.`,
          }
        }
        layoutId = found.id
      }
      return {
        summary: `added a slide${layoutId ? ` using the ${String(edit.layout)} layout` : ''}`,
        apply: async () => {
          context.presentation.slides.add(layoutId ? { layoutId } : undefined)
          await context.sync()
          const collection = context.presentation.slides
          collection.load('items')
          await context.sync()
          const created = collection.items[collection.items.length - 1]
          if (!created) return
          if (edit.title === undefined && edit.body === undefined) return
          const shapes = created.shapes
          shapes.load('items/type,items/name')
          await context.sync()
          const items = shapes.items
          let titleShape: PowerPoint.Shape | undefined
          let bodyShape: PowerPoint.Shape | undefined
          if (supportsPowerPointApi('1.8') && items.length > 0) {
            shapes.load('items/placeholderFormat/type')
            await context.sync()
            for (const shape of items) {
              if (String(shape.type) !== 'Placeholder') continue
              const kind = String(shape.placeholderFormat.type)
              if (!titleShape && (kind === 'Title' || kind === 'CenterTitle')) titleShape = shape
              else if (
                !bodyShape &&
                (kind === 'Body' ||
                  kind === 'Content' ||
                  kind === 'Subtitle' ||
                  kind === 'VerticalBody' ||
                  kind === 'VerticalContent')
              ) {
                bodyShape = shape
              }
            }
          }
          // Older builds (and blank layouts) have no readable placeholder type:
          // fall back to the classic title-then-body shape order.
          if (!titleShape) titleShape = items[0]
          if (!bodyShape) bodyShape = items[1] ?? (titleShape === items[0] ? undefined : items[0])
          if (titleShape && edit.title !== undefined) {
            const frame = textFrameOf(titleShape, String(titleShape.type))
            if (frame) frame.textRange.text = edit.title
          }
          if (bodyShape && edit.body !== undefined && bodyShape !== titleShape) {
            const frame = textFrameOf(bodyShape, String(bodyShape.type))
            if (frame) frame.textRange.text = edit.body
          }
        },
      }
    }

    case 'deleteSlides': {
      const guard = requireSet(REQUIREMENTS.slides, 'Deleting slides')
      if (guard) return { error: guard }
      if (edit.slides.length === 0) return { error: 'No slide numbers were given to delete.' }
      const targets: Array<{ index: number; slide: PowerPoint.Slide }> = []
      for (const index of edit.slides) {
        const slide = slideAt(slides, index, 'deleteSlides')
        if (isError(slide)) return slide
        targets.push({ index, slide })
      }
      const ordered = [...targets].sort((a, b) => b.index - a.index)
      return {
        summary: `deleted ${listSlides([...edit.slides].sort((a, b) => a - b))}`,
        apply: () => {
          for (const target of ordered) target.slide.delete()
        },
      }
    }

    case 'duplicateSlide': {
      const guard = requireSet(REQUIREMENTS.duplicate, 'Duplicating a slide')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'duplicateSlide')
      if (isError(slide)) return slide
      slide.load('id')
      await context.sync()
      const presentation = context.presentation.slides.exportAsBase64Presentation([slide])
      await context.sync()
      const base64 = presentation.value
      if (!base64) return { error: `Slide ${edit.slide} could not be exported for duplication.` }
      return {
        summary: `duplicated slide ${edit.slide}`,
        apply: () => {
          // Inserting after the source slide is the only placement the API
          // offers; there is no "duplicate" call and no separate reorder step.
          context.presentation.insertSlidesFromBase64(base64, {
            targetSlideId: slide.id,
            formatting: 'KeepSourceFormatting',
          })
        },
      }
    }

    case 'moveSlide': {
      const guard = requireSet(REQUIREMENTS.move, 'Moving a slide')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'moveSlide')
      if (isError(slide)) return slide
      const to = Number(edit.to)
      if (!Number.isInteger(to) || to < 0) {
        return { error: 'moveSlide needs a target position (zero-based) as "to".' }
      }
      if (to >= slides.length) {
        return {
          error: `Position ${to} does not exist — the deck has ${slides.length} slide${slides.length === 1 ? '' : 's'} (0–${slides.length - 1}). "to" is the final zero-based position.`,
        }
      }
      if (to === Number(edit.slide)) {
        return {
          summary: `left slide ${to} where it is`,
          apply: () => {},
        }
      }
      return {
        summary: `moved slide ${edit.slide} to position ${to}`,
        apply: () => {
          // `moveTo` takes the final zero-based index; later slides close the gap.
          slide.moveTo(to)
        },
      }
    }

    case 'setSlideSize': {
      const guard = requireSet(REQUIREMENTS.pageSetup, 'Setting the slide size')
      if (guard) return { error: guard }
      const width = Number(edit.width)
      const height = Number(edit.height)
      for (const [name, value] of [
        ['width', width],
        ['height', height],
      ] as const) {
        if (!Number.isFinite(value)) {
          return { error: `setSlideSize needs a numeric ${name} in inches.` }
        }
        if (value < MIN_SLIDE_INCHES || value > MAX_SLIDE_INCHES) {
          return {
            error: `Slide ${name} must be between ${MIN_SLIDE_INCHES} and ${MAX_SLIDE_INCHES} inches (asked for ${value}).`,
          }
        }
      }
      return {
        summary: `set the slide size to ${width} × ${height} in`,
        apply: () => {
          const pageSetup = context.presentation.pageSetup
          // The protocol is inches because that is what a human reads; Office.js
          // is points. Convert in exactly one place, as geometry does.
          pageSetup.slideWidth = Math.round(width * POINTS_PER_INCH * 100) / 100
          pageSetup.slideHeight = Math.round(height * POINTS_PER_INCH * 100) / 100
        },
      }
    }

    case 'addTextBox': {
      const guard = requireSet(REQUIREMENTS.text, 'Adding a text box')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'addTextBox')
      if (isError(slide)) return slide
      const geometry = resolveGeometry(edit.geometry)
      if (isError(geometry)) return geometry
      return {
        summary: `added a text box to slide ${edit.slide}`,
        apply: () => {
          slide.shapes.addTextBox(edit.text, geometry)
        },
      }
    }

    case 'addShape': {
      const guard = requireSet(REQUIREMENTS.text, 'Adding a shape')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'addShape')
      if (isError(slide)) return slide
      const neutral = String(edit.shapeType)
      const geometric = geometricShapeType(neutral as GeometricShape)
      const isLine = neutral === 'line'
      if (!isLine && !geometric) {
        return {
          error: `Unknown shape "${neutral}". Use rectangle, roundedRectangle, ellipse, triangle, rightTriangle, diamond, pentagon, hexagon, chevron, star, arrow, line, heart, or cloud.`,
        }
      }
      const geometry = resolveGeometry(edit.geometry)
      if (isError(geometry)) return geometry
      const fill = edit.fillColor !== undefined ? resolveColor(edit.fillColor) : undefined
      if (edit.fillColor !== undefined && !fill) {
        return { error: `"${edit.fillColor}" is not a fill colour (use #RRGGBB).` }
      }
      const line = edit.lineColor !== undefined ? resolveColor(edit.lineColor) : undefined
      if (edit.lineColor !== undefined && !line) {
        return { error: `"${edit.lineColor}" is not a line colour (use #RRGGBB).` }
      }
      if (
        edit.lineWidth !== undefined &&
        (!Number.isFinite(edit.lineWidth) || edit.lineWidth <= 0)
      ) {
        return { error: 'lineWidth must be a positive number of points.' }
      }
      return {
        summary: `added a ${neutral} to slide ${edit.slide}`,
        apply: () => {
          const shapes = slide.shapes
          const shape = isLine
            ? shapes.addLine(undefined, geometry)
            : shapes.addGeometricShape(geometric!, geometry)
          if (fill) shape.fill.setSolidColor(fill)
          if (line) {
            shape.lineFormat.color = line
            shape.lineFormat.visible = true
          }
          if (edit.lineWidth !== undefined) shape.lineFormat.weight = edit.lineWidth
          if (edit.text) {
            const frame = textFrameOf(shape, String(shape.type))
            if (frame) frame.textRange.text = edit.text
          }
        },
      }
    }

    case 'addImage': {
      const guard = requireSet(REQUIREMENTS.tables, 'Adding an image')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'addImage')
      if (isError(slide)) return slide
      const data = stripDataUrl(String(edit.data ?? ''))
      if (!isProbablyBase64(data)) {
        return { error: 'addImage needs base64 image bytes (without a data: prefix).' }
      }
      const geometry = resolveGeometry(edit.geometry)
      if (isError(geometry)) return geometry
      const placement: ResolvedGeometry = {
        left: geometry.left ?? DEFAULT_IMAGE.left,
        top: geometry.top ?? DEFAULT_IMAGE.top,
        width: geometry.width ?? DEFAULT_IMAGE.width,
        height: geometry.height ?? DEFAULT_IMAGE.height,
      }
      const canAlt = supportsPowerPointApi(REQUIREMENTS.altText)
      const altNote =
        edit.altText && canAlt
          ? ' with alt text'
          : edit.altText
            ? ' (alt text needs PowerPointApi 1.10)'
            : ''
      return {
        summary: `added a picture to slide ${edit.slide}${altNote}`,
        apply: () => {
          // Office.js has no add-picture API. A rectangle filled with the image
          // is the closest non-destructive equivalent: it renders the picture
          // and can carry alt text, but it is a shape, not a native picture, so
          // PowerPoint's crop and compress tools do not apply to it.
          const shape = slide.shapes.addGeometricShape('Rectangle', placement)
          shape.fill.setImage(data)
          if (edit.altText && canAlt) shape.altTextDescription = edit.altText
        },
      }
    }

    case 'addTable': {
      const guard = requireSet(REQUIREMENTS.tables, 'Adding a table')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'addTable')
      if (isError(slide)) return slide
      const table = tableGrid(edit.rows)
      if (isError(table)) return table
      const geometry = resolveGeometry(edit.geometry)
      if (isError(geometry)) return geometry
      const canStyle = supportsPowerPointApi(REQUIREMENTS.tableCells)
      const headerNote =
        edit.headerRow !== false && !canStyle ? ' (this build cannot highlight the header row)' : ''
      return {
        summary: `added a ${table.rowCount}×${table.columnCount} table to slide ${edit.slide}${headerNote}`,
        apply: () => {
          const shape = slide.shapes.addTable(table.rowCount, table.columnCount, {
            values: table.grid,
            ...geometry,
          })
          if (edit.headerRow !== false && canStyle) {
            shape.getTable().styleSettings.isFirstRowHighlighted = true
          }
        },
      }
    }

    case 'formatSlideText': {
      const guard = requireSet(REQUIREMENTS.text, 'Formatting slide text')
      if (guard) return { error: guard }
      if (needsFont18(edit.formatting)) {
        const fontGuard = requireSet(REQUIREMENTS.fonts, 'That font attribute')
        if (fontGuard) return { error: fontGuard }
      }
      if (edit.formatting.level !== undefined) {
        const levelGuard = requireSet(REQUIREMENTS.level, 'Setting an indent level')
        if (levelGuard) return { error: levelGuard }
      }
      const scope = await resolveFormatScope(context, slides, edit.target)
      if (isError(scope)) return scope
      const what = describeSlideFormatting(edit.formatting)
      const cells = scope.cells.flat().filter((c): c is PowerPoint.TableCell => c !== null)
      return {
        summary: `formatted ${scope.label}${what ? ` (${what})` : ''}`,
        apply: () => {
          for (const range of scope.ranges) {
            applyFont(range.font, edit.formatting)
            if (needsParagraphProps(edit.formatting)) applyParagraph(range, edit.formatting)
          }
          for (const cell of cells) applyCellFormat(cell, edit.formatting)
        },
      }
    }

    case 'deleteShape': {
      const guard = requireSet(REQUIREMENTS.shapes, 'Deleting a shape')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'deleteShape')
      if (isError(slide)) return slide
      const shape = await shapeAt(context, slide, edit.shape, 'deleteShape')
      if (isError(shape)) return shape
      return {
        summary: `deleted shape ${edit.shape} on slide ${edit.slide}`,
        apply: () => {
          shape.delete()
        },
      }
    }

    case 'setSlideBackground': {
      const guard = requireSet(REQUIREMENTS.background, 'Setting a slide background')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'setSlideBackground')
      if (isError(slide)) return slide
      const resolved = resolveBackground(edit.fill)
      if (isError(resolved)) return resolved
      return {
        summary: `set the background of slide ${edit.slide} to a ${resolved.type} fill${backgroundNote(resolved)}`,
        apply: () => {
          const fill = slide.background.fill
          applyBackground(fill, resolved)
        },
      }
    }

    case 'setAltText': {
      const guard = requireSet(REQUIREMENTS.altText, 'Setting alt text')
      if (guard) return { error: guard }
      const slide = slideAt(slides, edit.slide, 'setAltText')
      if (isError(slide)) return slide
      const shape = await shapeAt(context, slide, edit.shape, 'setAltText')
      if (isError(shape)) return shape
      return {
        summary: `set alt text on shape ${edit.shape} of slide ${edit.slide}`,
        apply: () => {
          shape.altTextDescription = edit.altText
          if (edit.title !== undefined) shape.altTextTitle = edit.title
        },
      }
    }

    case 'addSlideHyperlink': {
      const guard = requireSet(REQUIREMENTS.hyperlinks, 'Adding a hyperlink')
      if (guard) return { error: guard }
      const url = String(edit.url ?? '').trim()
      if (!URL_PATTERN.test(url)) {
        return { error: `"${url}" is not a link. Use an http(s):// or mailto: address.` }
      }
      const scope = await resolveFormatScope(context, slides, edit.target)
      if (isError(scope)) return scope
      if (scope.cells.some((cells) => cells.some(Boolean))) {
        return {
          error: 'Office.js cannot put a hyperlink on table text. Link a text frame instead.',
        }
      }
      if (scope.ranges.length === 0) return { error: 'There is no text to link.' }
      return {
        summary: `linked ${scope.label} to ${url}`,
        apply: () => {
          for (const range of scope.ranges) {
            if (edit.text) range.text = edit.text
            range.setHyperlink({ address: url })
          }
        },
      }
    }

    case 'replaceAll': {
      const guard = requireSet(REQUIREMENTS.text, 'Replacing text')
      if (guard) return { error: guard }
      const needle = String(edit.find ?? '').trim()
      if (!needle) return { error: 'Find text is required.' }
      if (needle.length > MAX_SEARCH_LENGTH) {
        return {
          error: `Find text is too long (${needle.length} chars, max ${MAX_SEARCH_LENGTH}).`,
        }
      }
      const scanned = await scanDeck(context, slides)
      // Count first. A replacement that hits nothing must say so rather than
      // reporting success, and a deck-wide change needs a count in its summary.
      let hits = 0
      for (const slide of scanned) {
        for (const shape of slide.shapes) {
          if (shape.text !== undefined) {
            hits += findIndices(
              shape.text,
              needle,
              edit.matchCase === true,
              edit.wholeWord === true,
            ).length
          }
          if (shape.table) {
            for (const row of shape.table.values) {
              for (const value of row) {
                if (value)
                  hits += findIndices(
                    value,
                    needle,
                    edit.matchCase === true,
                    edit.wholeWord === true,
                  ).length
              }
            }
          }
        }
      }
      if (hits === 0) return { error: `No occurrences of "${needle}" — nothing was changed.` }
      if (hits > MAX_SEARCH_HITS) {
        return {
          error: `"${needle}" matches ${hits} places. Narrow the search, or edit the slides directly.`,
        }
      }
      return {
        summary: `replaced ${hits} occurrence${hits === 1 ? '' : 's'} of "${needle}"`,
        apply: () => {
          for (const slide of scanned) {
            for (const shape of slide.shapes) {
              if (shape.range && shape.text !== undefined) {
                const result = replaceLiteral(
                  shape.text,
                  needle,
                  edit.replace,
                  edit.matchCase === true,
                  edit.wholeWord === true,
                )
                // Whole-frame assignment is the only replacement Office.js
                // offers; a multi-run paragraph keeps the first run's styling.
                if (result.count > 0) shape.range.text = result.text
              }
              if (shape.table) {
                shape.table.values.forEach((row, r) => {
                  row.forEach((value, c) => {
                    if (!value) return
                    const result = replaceLiteral(
                      value,
                      needle,
                      edit.replace,
                      edit.matchCase === true,
                      edit.wholeWord === true,
                    )
                    if (result.count === 0) return
                    const cell = shape.table!.cells[r * shape.table!.columnCount + c]
                    if (cell) cell.text = result.text
                  })
                })
              }
            }
          }
        },
      }
    }

    default:
      return { error: `${(edit as Edit).kind} is not supported in PowerPoint.` }
  }
}

function backgroundNote(fill: ResolvedBackground): string {
  if (fill.type === 'gradient' || fill.type === 'picture') return ` (${fill.note})`
  return ''
}

function applyBackground(fill: PowerPoint.SlideBackgroundFill, resolved: ResolvedBackground): void {
  switch (resolved.type) {
    case 'solid':
      fill.setSolidFill({ color: resolved.color })
      return
    case 'gradient':
      // Stops and angle have no setter; choosing the gradient type is all the
      // 1.10 API offers, and the summary says so.
      fill.setGradientFill({ type: 'Linear' })
      return
    case 'pattern':
      fill.setPatternFill({
        pattern: resolved.pattern,
        foregroundColor: resolved.foregroundColor,
        backgroundColor: resolved.backgroundColor,
      })
      return
    case 'picture':
      fill.setPictureOrTextureFill({ imageBase64: resolved.data, transparency: 0 })
      return
  }
}

// ─── Snapshot shape ──────────────────────────────────────────────────────

interface SnapshotFont {
  bold: boolean | null
  italic: boolean | null
  underline: string | null
  color: string | null
  size: number | null
  name: string | null
  strikethrough?: boolean | null
  superscript?: boolean | null
  subscript?: boolean | null
  allCaps?: boolean | null
}

interface SnapshotShape {
  index: number
  type: string
  text: string | null
  table?: { rowCount: number; columnCount: number; values: string[][] }
  left?: number
  top?: number
  width?: number
  height?: number
  font?: SnapshotFont
  alignment?: string | null
  level?: number
  bullet?: boolean | null
}

interface SnapshotSlidesData {
  kind: string
  shapeCount: number
  /** Slide ids in deck order. Optional for snapshots taken before it was added. */
  order?: string[]
  slides: Array<{ index: number; id: string; shapes: SnapshotShape[] }>
}

// Re-exported so the tool pack can share the exact vocabulary the adapter
// validates against.
export { normalizeSlideFormatting } from './powerpointFormat'
