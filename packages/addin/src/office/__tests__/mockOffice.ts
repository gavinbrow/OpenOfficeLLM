// Minimal Office.js fakes for adapter tests (P4.24).
//
// Models the proxy-object pattern the real API uses: you call `load()` to
// declare what you want, `sync()` resolves it, and reading a property before a
// sync gives you nothing. Getting that shape right is the point — a mock that
// returns values immediately would pass tests that the real Word rejects.
//
// Property writes are *recorded* rather than swallowed. An earlier version of
// this mock accepted `font.bold = true` into a black hole, which meant the
// formatting path could be broken in every direction and every test still
// passed — precisely the failure this file exists to catch.

export interface MockParagraph {
  text: string
  style: string
  /** Set via the locale-neutral `styleBuiltIn` setter. */
  styleBuiltIn?: string
  /** Records what insertText was called with, for assertions. */
  inserted?: { text: string; location: string }
  comments: string[]
  font: Record<string, unknown>
  /** Paragraph-level properties: alignment, spacing, indents, outline level. */
  props: Record<string, unknown>
  deleted?: boolean
  /** Set when the paragraph is attached to a list. */
  list?: { id: number; level: number }
  detachedFromList?: boolean
}

export function makeParagraph(text: string, style = 'Normal'): MockParagraph {
  return { text, style, comments: [], font: {}, props: {} }
}

/** A recording stand-in for Word.Font — every setter lands in `sink`. */
function fontProxy(sink: Record<string, unknown>) {
  return new Proxy({} as Record<string, unknown>, {
    set: (_t, key, value) => {
      sink[String(key)] = value
      return true
    },
    get: (_t, key) => (key === 'load' ? () => undefined : sink[String(key)]),
  })
}

interface RangeRecord {
  text: string
  font: Record<string, unknown>
  hyperlink?: string
  styleBuiltIn?: string
  fields: string[]
}

class ParagraphProxy {
  constructor(
    readonly p: MockParagraph,
    private pending: Array<() => void>,
    private state: WordDocState,
  ) {}

  get text() {
    return this.p.text
  }
  get style() {
    return this.p.style
  }
  set style(v: string) {
    this.p.style = v
  }
  set styleBuiltIn(v: string) {
    this.p.styleBuiltIn = v
  }
  get styleBuiltIn() {
    return this.p.styleBuiltIn ?? ''
  }
  get isListItem() {
    return this.p.list !== undefined
  }

  // A getter, not a field: class fields initialize before the constructor's
  // parameter properties exist under useDefineForClassFields.
  get font() {
    return fontProxy(this.p.font)
  }

  load() {
    return undefined
  }

  // Paragraph-level properties all land in `props`, so a test can assert on
  // exactly what the adapter set without the mock enumerating each one.
  set alignment(v: string) {
    this.p.props.alignment = v
  }
  set lineSpacing(v: number) {
    this.p.props.lineSpacing = v
  }
  set spaceBefore(v: number) {
    this.p.props.spaceBefore = v
  }
  set spaceAfter(v: number) {
    this.p.props.spaceAfter = v
  }
  set leftIndent(v: number) {
    this.p.props.leftIndent = v
  }
  set rightIndent(v: number) {
    this.p.props.rightIndent = v
  }
  set firstLineIndent(v: number) {
    this.p.props.firstLineIndent = v
  }
  set outlineLevel(v: number) {
    this.p.props.outlineLevel = v
  }

  insertText(text: string, location: string) {
    this.pending.push(() => {
      this.p.text = text
      this.p.inserted = { text, location }
    })
  }

  insertParagraph(text: string, location: string) {
    const created = makeParagraph(text)
    this.pending.push(() => {
      const at = this.state.paragraphs.indexOf(this.p)
      this.state.paragraphs.splice(location === 'Before' ? at : at + 1, 0, created)
    })
    return new ParagraphProxy(created, this.pending, this.state)
  }

  insertTable(rowCount: number, columnCount: number, location: string, values: string[][]) {
    return makeTableProxy(this.state, this.pending, {
      rowCount,
      columnCount,
      values,
      location,
    })
  }

  insertBreak(breakType: string, location: string) {
    this.pending.push(() => this.state.breaks.push({ type: breakType, location }))
  }

  delete() {
    this.pending.push(() => {
      this.p.deleted = true
      const at = this.state.paragraphs.indexOf(this.p)
      if (at >= 0) this.state.paragraphs.splice(at, 1)
    })
  }

  startNewList() {
    const id = ++this.state.nextListId
    this.pending.push(() => (this.p.list = { id, level: 0 }))
    return {
      id,
      load: () => undefined,
      setLevelBullet: (level: number, bullet: string) =>
        this.pending.push(() => this.state.lists.push({ id, level, kind: 'bullet', bullet })),
      setLevelNumbering: (level: number, numbering: string) =>
        this.pending.push(() => this.state.lists.push({ id, level, kind: 'number', numbering })),
    }
  }

  attachToList(listId: number, level: number) {
    this.pending.push(() => (this.p.list = { id: listId, level }))
  }

  detachFromList() {
    this.pending.push(() => {
      this.p.list = undefined
      this.p.detachedFromList = true
    })
  }

  getRange() {
    const record: RangeRecord = { text: this.p.text, font: this.p.font, fields: [] }
    this.state.ranges.push(record)
    return makeRangeProxy(record, this.pending, this.state, [this])
  }
}

function makeRangeProxy(
  record: RangeRecord,
  pending: Array<() => void>,
  state: WordDocState,
  paragraphs: ParagraphProxy[],
  onReplace?: (text: string) => void,
) {
  return {
    load: () => undefined,
    get text() {
      return record.text
    },
    font: fontProxy(record.font),
    get paragraphs() {
      return { load: () => undefined, items: paragraphs }
    },
    set hyperlink(v: string) {
      record.hyperlink = v
      state.hyperlinks.push({ text: record.text, url: v })
    },
    set styleBuiltIn(v: string) {
      record.styleBuiltIn = v
    },
    insertText: (text: string, location: string) => {
      pending.push(() => {
        record.text = text
        if (onReplace) onReplace(text)
        else if (paragraphs[0]) paragraphs[0].p.text = text
        state.rangeEdits.push({ text, location })
      })
    },
    insertComment: (t: string) => pending.push(() => paragraphs[0]?.p.comments.push(t)),
    insertField: (location: string, fieldType: string) =>
      pending.push(() => record.fields.push(`${fieldType}@${location}`)),
  }
}

function makeTableProxy(
  state: WordDocState,
  pending: Array<() => void>,
  spec: { rowCount: number; columnCount: number; values: string[][]; location: string },
) {
  const table: MockTable = {
    rowCount: spec.rowCount,
    columnCount: spec.columnCount,
    values: spec.values,
    location: spec.location,
    headerRowCount: 0,
  }
  pending.push(() => state.tables.push(table))
  return {
    set headerRowCount(v: number) {
      table.headerRowCount = v
    },
    set style(v: string) {
      table.style = v
    },
    set styleBuiltIn(v: string) {
      table.styleBuiltIn = v
    },
  }
}

export interface MockTable {
  rowCount: number
  columnCount: number
  values: string[][]
  location: string
  headerRowCount: number
  style?: string
  styleBuiltIn?: string
}

export interface MockHeaderFooter {
  /** 'header' or 'footer'. */
  part: string
  cleared: boolean
  text: string
  alignment?: string
  fields: string[]
}

export interface WordDocState {
  paragraphs: MockParagraph[]
  selectionText: string
  /** Set by insertText on the selection. */
  selectionEdits: Array<{ text: string; location: string }>
  /** Set by insertText on any non-selection range. */
  rangeEdits: Array<{ text: string; location: string }>
  ooxml: string
  tables: MockTable[]
  breaks: Array<{ type: string; location: string }>
  hyperlinks: Array<{ text: string; url: string }>
  lists: Array<{ id: number; level: number; kind: string; bullet?: string; numbering?: string }>
  headerFooters: MockHeaderFooter[]
  /** Every range handed out, so tests can inspect formatting applied to search
   *  hits and to the body as a whole. */
  ranges: RangeRecord[]
  sectionCount: number
  nextListId: number
}

/**
 * Install a fake `Word` global. Returns the mutable document state so a test
 * can assert on what the adapter actually did.
 */
export function installWordMock(initial: Partial<WordDocState> = {}): WordDocState {
  const state: WordDocState = {
    paragraphs: initial.paragraphs ?? [],
    selectionText: initial.selectionText ?? '',
    selectionEdits: [],
    rangeEdits: [],
    ooxml: initial.ooxml ?? '<w:document/>',
    tables: [],
    breaks: [],
    hyperlinks: [],
    lists: [],
    headerFooters: [],
    ranges: [],
    sectionCount: initial.sectionCount ?? 1,
    nextListId: 0,
  }

  const InsertLocation = {
    replace: 'Replace',
    after: 'After',
    before: 'Before',
    start: 'Start',
    end: 'End',
  }
  // Only the enums the adapter actually dereferences at runtime. Alignment,
  // underline, and break values are assigned as string literals — the Office.js
  // typings accept them, and a literal cannot go stale against a mock.
  const UnderlineType = { single: 'Single', none: 'None', double: 'Double' }
  const ChangeTrackingMode = { off: 'Off', trackAll: 'TrackAll' }
  const ListBullet = { solid: 'Solid', hollow: 'Hollow' }
  const ListNumbering = { arabic: 'Arabic', upperRoman: 'UpperRoman' }
  const FieldType = { page: 'Page', numPages: 'NumPages' }

  async function run<T>(cb: (context: unknown) => Promise<T>): Promise<T> {
    const pending: Array<() => void> = []

    const proxyFor = new Map<MockParagraph, ParagraphProxy>()
    const paragraphProxy = (p: MockParagraph) => {
      // Stable identity per run, so an adapter that resolves the same paragraph
      // twice sees one object — as it would against the real API.
      let existing = proxyFor.get(p)
      if (!existing) {
        existing = new ParagraphProxy(p, pending, state)
        proxyFor.set(p, existing)
      }
      return existing
    }

    const paragraphsCollection = (items = state.paragraphs) => ({
      load: () => undefined,
      get items() {
        return items.map(paragraphProxy)
      },
    })

    function searchCollection(
      needle: string,
      options?: { matchCase?: boolean; matchWholeWord?: boolean },
    ) {
      const hits: ReturnType<typeof makeRangeProxy>[] = []
      for (const p of state.paragraphs) {
        const flags = options?.matchCase ? 'g' : 'gi'
        const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
        const pattern = options?.matchWholeWord ? `\\b${escaped}\\b` : escaped
        const matches = [...p.text.matchAll(new RegExp(pattern, flags))]
        for (const m of matches) {
          const record: RangeRecord = { text: m[0], font: {}, fields: [] }
          state.ranges.push(record)
          hits.push(
            makeRangeProxy(record, pending, state, [paragraphProxy(p)], (replacement) => {
              // Each queued hit replaces the leftmost remaining occurrence.
              p.text = p.text.replace(
                new RegExp(pattern, options?.matchCase ? '' : 'i'),
                replacement,
              )
            }),
          )
        }
      }
      return { load: () => undefined, items: hits }
    }

    const bodyRecord: RangeRecord = { text: '', font: {}, fields: [] }
    const body = {
      load: () => undefined,
      get text() {
        return state.paragraphs.map((p) => p.text).join('\r')
      },
      get paragraphs() {
        return paragraphsCollection()
      },
      font: fontProxy(bodyRecord.font),
      getRange: () => {
        state.ranges.push(bodyRecord)
        return makeRangeProxy(bodyRecord, pending, state, state.paragraphs.map(paragraphProxy))
      },
      search: searchCollection,
      getOoxml: () => ({ value: state.ooxml }),
      insertOoxml: (xml: string) => pending.push(() => (state.ooxml = xml)),
      insertParagraph: (text: string, location: string) => {
        const created = makeParagraph(text)
        pending.push(() => {
          if (location === 'Start') state.paragraphs.unshift(created)
          else state.paragraphs.push(created)
        })
        return paragraphProxy(created)
      },
      insertTable: (rowCount: number, columnCount: number, location: string, values: string[][]) =>
        makeTableProxy(state, pending, { rowCount, columnCount, values, location }),
      insertBreak: (breakType: string, location: string) =>
        pending.push(() => state.breaks.push({ type: breakType, location })),
    }

    const selection = {
      load: () => undefined,
      get text() {
        return state.selectionText
      },
      get paragraphs() {
        // With no selection Word still reports the paragraph holding the cursor.
        return paragraphsCollection(state.paragraphs.slice(0, 1))
      },
      font: fontProxy({}),
      insertText: (text: string, location: string) =>
        pending.push(() => state.selectionEdits.push({ text, location })),
    }

    function headerFooterBody(part: string) {
      const record: MockHeaderFooter = { part, cleared: false, text: '', fields: [] }
      pending.push(() => state.headerFooters.push(record))
      return {
        clear: () => pending.push(() => (record.cleared = true)),
        insertParagraph: (text: string, _location: string) => {
          pending.push(() => (record.text = text))
          const paragraph = {
            set alignment(v: string) {
              record.alignment = v
            },
            insertText: (t: string) => pending.push(() => (record.text += t)),
            getRange: () => ({
              insertField: (_loc: string, fieldType: string) =>
                pending.push(() => record.fields.push(fieldType)),
            }),
          }
          return paragraph
        },
      }
    }

    const sections = {
      load: () => undefined,
      items: Array.from({ length: state.sectionCount }, () => ({
        getHeader: () => headerFooterBody('header'),
        getFooter: () => headerFooterBody('footer'),
      })),
    }

    const context = {
      document: {
        body,
        sections,
        getSelection: () => selection,
        load: () => undefined,
        changeTrackingMode: ChangeTrackingMode.off,
      },
      sync: async () => {
        // Flush queued mutations, exactly as a real sync() would.
        for (const op of pending.splice(0)) op()
      },
    }
    // A real Word.run flushes queued commands when the callback resolves,
    // error or not — the behaviour that makes a rejected batch commit its
    // earlier edits unless the adapter validates before queueing anything.
    try {
      return await cb(context)
    } finally {
      for (const op of pending.splice(0)) op()
    }
  }

  ;(globalThis as Record<string, unknown>).Word = {
    run,
    InsertLocation,
    UnderlineType,
    ChangeTrackingMode,
    ListBullet,
    ListNumbering,
    FieldType,
  }
  return state
}

export interface ExcelSheetState {
  name: string
  /** Row-major, including the header row. */
  values: unknown[][]
  formulas: unknown[][]
  /** Records writes so tests can assert. */
  writes: Array<{ address: string; kind: 'values' | 'formulas'; payload: unknown }>
  /** Every worksheet in this mock workbook, including this one. Set by
   *  installExcelMock so a test can drive a multi-sheet restore. */
  sheets?: ExcelSheetState[]
}

/** One worksheet passed to `installExcelMock({ sheets: [...] })`. */
export interface MockSheetSpec {
  name: string
  values: unknown[][]
  formulas?: unknown[][]
}

function isBlankCell(v: unknown): boolean {
  return v === null || v === undefined || v === ''
}

function gridWidth(grid: unknown[][]): number {
  let width = 0
  for (const row of grid) width = Math.max(width, row.length)
  return width
}

function ensureSize(grid: unknown[][], rows: number, columns: number): void {
  while (grid.length < rows) grid.push([])
  for (let r = 0; r < rows; r++) {
    while (grid[r].length < columns) grid[r].push('')
  }
}

function gridView(
  grid: unknown[][],
  originRow: number,
  originCol: number,
  rowIndex: number,
  columnIndex: number,
  rowCount: number,
  columnCount: number,
): unknown[][] {
  return Array.from({ length: rowCount }, (_, r) =>
    Array.from(
      { length: columnCount },
      (_, c) => grid[rowIndex + r - originRow]?.[columnIndex + c - originCol] ?? '',
    ),
  )
}

/** Drop blank trailing rows and columns so a cleared range reports the used
 *  range a real sheet would (e.g. after a restore shrinks it back). */
function trimTrailing(grid: unknown[][]): void {
  while (grid.length > 0 && grid[grid.length - 1].every(isBlankCell)) grid.pop()
  let width = gridWidth(grid)
  while (width > 0 && grid.every((row) => isBlankCell(row[width - 1]))) {
    for (const row of grid) row.length = Math.min(row.length, width - 1)
    width--
  }
}

function writeRegion(
  sheet: ExcelSheetState,
  originRow: number,
  originCol: number,
  rowIndex: number,
  columnIndex: number,
  payload: unknown[][],
  kind: 'values' | 'formulas',
): void {
  const rows = payload.length
  const columns = payload[0]?.length ?? 0
  const grid = kind === 'values' ? sheet.values : sheet.formulas
  // Ranges are addressed in sheet coordinates; the mock stores the used range
  // from its own origin (non-zero only in the offset-range test).
  const storeRow = rowIndex - originRow
  const storeCol = columnIndex - originCol
  if (storeRow < 0 || storeCol < 0) return
  ensureSize(grid, storeRow + rows, storeCol + columns)
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < columns; c++) {
      grid[storeRow + r][storeCol + c] = payload[r][c] ?? ''
    }
  }
  if (kind === 'formulas') {
    // Excel recalculates formula cells, which the mock cannot do. Mirror the
    // literal cells (formulas grid carries their value) back into `values` so
    // restored values read correctly for everything that is not a formula.
    ensureSize(sheet.values, storeRow + rows, storeCol + columns)
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < columns; c++) {
        const v = payload[r][c]
        if (!(typeof v === 'string' && v.startsWith('='))) {
          sheet.values[storeRow + r][storeCol + c] = v ?? ''
        }
      }
    }
  }
}

function clearRegion(
  sheet: ExcelSheetState,
  originRow: number,
  originCol: number,
  rowIndex: number,
  columnIndex: number,
  rowCount: number,
  columnCount: number,
): void {
  const storeRow = rowIndex - originRow
  const storeCol = columnIndex - originCol
  if (storeRow < 0 || storeCol < 0) return
  for (const grid of [sheet.values, sheet.formulas]) {
    ensureSize(grid, storeRow + rowCount, storeCol + columnCount)
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < columnCount; c++) grid[storeRow + r][storeCol + c] = ''
    }
    trimTrailing(grid)
  }
}

export function installExcelMock(
  initial: Omit<Partial<ExcelSheetState>, 'sheets'> & {
    /** Multiple worksheets, with `name` selecting the active one. */
    sheets?: MockSheetSpec[]
    selectedAddress?: string
    selectedSize?: [number, number]
    /** Zero-based sheet origin of the used range (default A1). */
    usedRangeRowIndex?: number
    usedRangeColumnIndex?: number
  } = {},
): ExcelSheetState {
  const primary: ExcelSheetState = {
    name: initial.name ?? 'Sheet1',
    // Copy the grids: mock writes mutate them, and test fixtures reuse row
    // arrays across cases (`sheet()` returns the module-level HEADER/ROWS).
    values: (initial.values ?? []).map((row) => [...row]),
    formulas: (initial.formulas ?? initial.values ?? []).map((row) => [...row]),
    writes: [],
  }
  const sheets: ExcelSheetState[] = initial.sheets
    ? initial.sheets.map((s) => ({
        name: s.name,
        values: s.values.map((row) => [...row]),
        formulas: (s.formulas ?? s.values).map((row) => [...row]),
        writes: [],
      }))
    : [primary]
  const active = sheets.find((s) => s.name === primary.name) ?? sheets[0] ?? primary
  for (const s of sheets) s.sheets = sheets

  const usedRow = initial.usedRangeRowIndex ?? 0
  const usedCol = initial.usedRangeColumnIndex ?? 0

  function colLetter(index: number): string {
    let n = index
    let out = ''
    do {
      out = String.fromCharCode(65 + (n % 26)) + out
      n = Math.floor(n / 26) - 1
    } while (n >= 0)
    return out
  }

  function rangeAddress(
    rowIndex: number,
    columnIndex: number,
    rowCount: number,
    columnCount: number,
  ): string {
    const start = `${colLetter(columnIndex)}${rowIndex + 1}`
    if (rowCount <= 1 && columnCount <= 1) return start
    return `${start}:${colLetter(columnIndex + columnCount - 1)}${rowIndex + rowCount}`
  }

  function makeRange(
    sheet: ExcelSheetState,
    rowIndex: number,
    columnIndex: number,
    rowCount: number,
    columnCount: number,
    address = rangeAddress(rowIndex, columnIndex, rowCount, columnCount),
    originRow = usedRow,
    originCol = usedCol,
  ) {
    return {
      address,
      rowCount,
      columnCount,
      rowIndex,
      columnIndex,
      load: () => undefined,
      get values() {
        return gridView(
          sheet.values,
          originRow,
          originCol,
          rowIndex,
          columnIndex,
          rowCount,
          columnCount,
        )
      },
      set values(v: unknown[][]) {
        sheet.writes.push({ address, kind: 'values', payload: v })
        writeRegion(sheet, originRow, originCol, rowIndex, columnIndex, v, 'values')
      },
      get formulas() {
        return gridView(
          sheet.formulas,
          originRow,
          originCol,
          rowIndex,
          columnIndex,
          rowCount,
          columnCount,
        )
      },
      set formulas(v: unknown[][]) {
        sheet.writes.push({ address, kind: 'formulas', payload: v })
        writeRegion(sheet, originRow, originCol, rowIndex, columnIndex, v, 'formulas')
      },
      set numberFormat(v: unknown) {
        sheet.writes.push({ address, kind: 'values', payload: v })
      },
      format: { font: {}, fill: {} },
      clear: () => {
        sheet.writes.push({ address, kind: 'values', payload: null })
        clearRegion(sheet, originRow, originCol, rowIndex, columnIndex, rowCount, columnCount)
      },
      getRow: (i: number) =>
        makeRange(
          sheet,
          rowIndex + i,
          columnIndex,
          Math.max(0, rowCount - i),
          columnCount,
          undefined,
          originRow,
          originCol,
        ),
      getResizedRange: (rowDelta: number, columnDelta = 0) =>
        makeRange(
          sheet,
          rowIndex,
          columnIndex,
          Math.max(0, rowCount + rowDelta),
          Math.max(0, columnCount + columnDelta),
          undefined,
          originRow,
          originCol,
        ),
    }
  }

  function sheetProxy(sheet: ExcelSheetState) {
    return {
      get name() {
        return sheet.name
      },
      load: () => undefined,
      getUsedRange: () =>
        makeRange(sheet, usedRow, usedCol, sheet.values.length, gridWidth(sheet.values)),
      getRange: (addr: string) => {
        // A cell being read for the clobber check must report its own formula.
        const r = parseRange(addr) ?? { row: 0, col: 0, rows: 1, cols: 1 }
        return makeRange(sheet, r.row, r.col, r.rows, r.cols, addr)
      },
    }
  }

  async function run<T>(cb: (context: unknown) => Promise<T>): Promise<T> {
    const context = {
      workbook: {
        worksheets: {
          load: () => undefined,
          get items() {
            return sheets.map(sheetProxy)
          },
          getActiveWorksheet: () => sheetProxy(active),
          getItem: (name: string) => {
            const found = sheets.find((s) => s.name === name)
            if (!found) throw new Error(`ItemNotFound: ${name}`)
            return sheetProxy(found)
          },
        },
        getSelectedRange: () => {
          const addr = initial.selectedAddress ?? 'A1'
          const r = parseRange(addr) ?? { row: 0, col: 0, rows: 1, cols: 1 }
          return makeRange(
            active,
            r.row,
            r.col,
            initial.selectedSize?.[0] ?? r.rows,
            initial.selectedSize?.[1] ?? r.cols,
            addr,
          )
        },
      },
      sync: async () => undefined,
    }
    return cb(context)
  }

  ;(globalThis as Record<string, unknown>).Excel = { run }
  return active
}

function colIndex(letter: string): number {
  let n = 0
  for (const c of letter.toUpperCase()) n = n * 26 + (c.charCodeAt(0) - 64)
  return n - 1
}

function parseAddr(addr: string): { row: number; col: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(addr.trim())
  if (!m) return null
  return { row: Number(m[2]) - 1, col: colIndex(m[1]) }
}

function parseRange(addr: string): { row: number; col: number; rows: number; cols: number } | null {
  const [start, end] = addr.split(':')
  const from = parseAddr(start)
  if (!from) return null
  const to = end ? parseAddr(end) : from
  if (!to) return null
  return {
    row: Math.min(from.row, to.row),
    col: Math.min(from.col, to.col),
    rows: Math.abs(to.row - from.row) + 1,
    cols: Math.abs(to.col - from.col) + 1,
  }
}

export function uninstallOfficeMocks(): void {
  delete (globalThis as Record<string, unknown>).Word
  delete (globalThis as Record<string, unknown>).Excel
  delete (globalThis as Record<string, unknown>).PowerPoint
  delete (globalThis as Record<string, unknown>).Office
}

// ─── PowerPoint ──────────────────────────────────────────────────────────

export interface MockPptFont {
  bold?: boolean | null
  italic?: boolean | null
  underline?: string | null
  strikeThrough?: boolean | null
  superscript?: boolean | null
  subscript?: boolean | null
  allCaps?: boolean | null
  color?: string | null
  size?: number | null
  fontName?: string | null
}

export interface MockPptShape {
  id: string
  name: string
  /** PowerPoint.ShapeType value: Placeholder, TextBox, GeometricShape, Table… */
  type: string
  text: string
  /** Present for placeholder shapes; what the title/body lookup reads. */
  placeholderType?: string
  table?: { rowCount: number; columnCount: number; values: string[][] }
  left: number
  top: number
  width: number
  height: number
  font: MockPptFont
  alignment?: string | null
  level?: number
  bullet?: boolean
  altTextDescription?: string
  altTextTitle?: string
  fill?: { solid?: string; image?: string }
  line?: { color?: string; weight?: number; visible?: boolean }
  /** Per-cell formatting, keyed "row,col", so table formatting survives the
   *  proxy that wrote it. */
  cellFonts?: Record<string, MockPptFont>
  cellAlignment?: Record<string, string | null>
  cellLevel?: Record<string, number>
  deleted?: boolean
}

export interface MockPptSlide {
  id: string
  shapes: MockPptShape[]
  height?: number
  width?: number
}

export interface MockPptSlideSpec {
  title?: string
  shapes?: Array<{
    text?: string
    type?: string
    name?: string
    placeholderType?: string
    table?: string[][]
    left?: number
    top?: number
    width?: number
    height?: number
  }>
}

export interface MockPptBackgroundRecord {
  slide: number
  type: string
  color?: string
  pattern?: string
  foregroundColor?: string
  backgroundColor?: string
  image?: string
  gradientType?: string
}

export interface MockPptHyperlink {
  text: string
  url: string
}

/** A text range handed out by the mock, so tests can assert on formatting that
 *  landed on a search hit or a slide as a whole. */
export interface MockPptRangeRecord {
  text: string
  font: MockPptFont
  alignment?: string | null
  level?: number
  bullet?: boolean
}

export interface PowerPointState {
  slides: MockPptSlide[]
  /** Text reported as selected, or '' when nothing is. */
  selectionText: string
  /** Which slide the selection / current slide is on. */
  selectionSlide: number
  requirementVersion: string
  /** Base64 payloads passed to insertSlidesFromBase64. */
  insertedBase64: string[]
  /** How many times slides were exported for duplication. */
  exportedSlides: number
  backgrounds: MockPptBackgroundRecord[]
  hyperlinks: MockPptHyperlink[]
  ranges: MockPptRangeRecord[]
  /** Table style changes, for the header-row assertion. */
  tableStyles: Array<{ firstRowHighlighted: boolean }>
  /** Deck slide size in points (PowerPoint's unit). Defaults to 16:9. */
  pageSize: { width: number; height: number }
  /** Reorder calls, in the order they were applied. */
  moves: Array<{ id: string; to: number }>
  /** Every slide or shape render asked of getImageAsBase64, by slide index. */
  imageRenders: Array<{ slide: number; shape?: number; width?: number }>
  nextId: number
  nextSlideId: number
  addSlideCalls: number
}

/** A 1×1 PNG as bare base64 — real image bytes, so a test that decodes what
 *  "getImageAsBase64" returned is decoding something valid. */
export const TINY_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

/** Compare dotted requirement versions. 1.10 > 1.8 > 1.4. */
function versionAtLeast(version: string, minimum: string): boolean {
  const a = version.split('.').map((n) => Number(n) || 0)
  const b = minimum.split('.').map((n) => Number(n) || 0)
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    const x = a[i] ?? 0
    const y = b[i] ?? 0
    if (x !== y) return x > y
  }
  return true
}

function defaultFont(): MockPptFont {
  return {}
}

/**
 * Install a fake `PowerPoint` (and the `Office` requirement probe it reads).
 *
 * Mutations that add or remove slides/shapes are queued and flushed on
 * `sync()`, exactly as the real API does — which is what lets the tests prove
 * that a rejected batch committed nothing. Property writes are recorded rather
 * than swallowed, so a formatter that sets nothing cannot pass.
 */
export function installPowerPointMock(
  initial: {
    slides?: MockPptSlideSpec[]
    selectionText?: string
    selectionSlide?: number
    /** Highest PowerPointApi requirement set this fake build supports. */
    requirementVersion?: string
  } = {},
): PowerPointState {
  const state: PowerPointState = {
    slides: [],
    selectionText: initial.selectionText ?? '',
    selectionSlide: initial.selectionSlide ?? 0,
    requirementVersion: initial.requirementVersion ?? '1.10',
    insertedBase64: [],
    exportedSlides: 0,
    backgrounds: [],
    hyperlinks: [],
    ranges: [],
    tableStyles: [],
    pageSize: { width: 960, height: 540 },
    moves: [],
    imageRenders: [],
    nextId: 1,
    nextSlideId: 1,
    addSlideCalls: 0,
  }

  const makeShape = (
    partial: Partial<MockPptShape> & { type?: string; text?: string },
  ): MockPptShape => {
    const table = partial.table
      ? {
          rowCount: partial.table.rowCount,
          columnCount: partial.table.columnCount,
          values: partial.table.values.map((row) => [...row]),
        }
      : undefined
    return {
      id: `shape-${state.nextId++}`,
      name: partial.name ?? `${partial.type ?? 'Shape'} ${state.nextId}`,
      type: partial.type ?? 'TextBox',
      text: partial.text ?? '',
      placeholderType: partial.placeholderType,
      table,
      left: partial.left ?? 72,
      top: partial.top ?? 72,
      width: partial.width ?? 200,
      height: partial.height ?? 100,
      font: { ...defaultFont(), ...partial.font },
      alignment: partial.alignment ?? 'Left',
      level: partial.level ?? 0,
      bullet: partial.bullet ?? false,
      fill: partial.fill,
      line: partial.line,
    }
  }

  // Seed slides from specs.
  state.slides = (initial.slides ?? []).map((spec) => {
    const shapes: MockPptShape[] = []
    if (spec.title !== undefined) {
      shapes.push(
        makeShape({
          type: 'Placeholder',
          placeholderType: 'Title',
          name: 'Title 1',
          text: spec.title,
        }),
      )
    }
    for (const shapeSpec of spec.shapes ?? []) {
      const table = shapeSpec.table
        ? {
            rowCount: shapeSpec.table.length,
            columnCount: Math.max(0, ...shapeSpec.table.map((r) => r.length)),
            values: shapeSpec.table.map((r) => [...r]),
          }
        : undefined
      shapes.push(
        makeShape({
          type: shapeSpec.type ?? (table ? 'Table' : 'Placeholder'),
          name: shapeSpec.name ?? (table ? 'Table' : 'Content'),
          placeholderType: shapeSpec.placeholderType ?? (table ? undefined : 'Body'),
          text: shapeSpec.text ?? '',
          table,
          left: shapeSpec.left,
          top: shapeSpec.top,
          width: shapeSpec.width,
          height: shapeSpec.height,
        }),
      )
    }
    return { id: `slide-${state.nextSlideId++}`, shapes }
  })

  // The deck's single master's layouts. `type` is what the adapter matches on;
  // `name` is what a localized deck would present.
  const layouts = [
    { id: 'layout-title', name: 'Title Slide', type: 'Title' },
    { id: 'layout-content', name: 'Title and Content', type: 'Text' },
    { id: 'layout-section', name: 'Section Header', type: 'SectionHeader' },
    { id: 'layout-two', name: 'Two Content', type: 'TwoColumnText' },
    { id: 'layout-comparison', name: 'Comparison', type: 'Comparison' },
    { id: 'layout-titleonly', name: 'Title Only', type: 'TitleOnly' },
    { id: 'layout-blank', name: 'Blank', type: 'Blank' },
    { id: 'layout-caption', name: 'Content with Caption', type: 'ContentWithCaption' },
    { id: 'layout-picture', name: 'Picture with Caption', type: 'PictureWithCaption' },
  ]

  /** Shapes a PowerPoint layout starts with. */
  function shapesForLayout(layoutId: string | undefined): MockPptShape[] {
    const layout = layouts.find((l) => l.id === layoutId) ?? layouts[1]
    const title = () =>
      makeShape({ type: 'Placeholder', placeholderType: 'Title', name: 'Title 1', text: '' })
    if (layout.type === 'Blank') return []
    if (layout.type === 'TitleOnly') return [title()]
    if (layout.type === 'Title') {
      return [
        title(),
        makeShape({
          type: 'Placeholder',
          placeholderType: 'Subtitle',
          name: 'Subtitle 2',
          text: '',
        }),
      ]
    }
    return [
      title(),
      makeShape({ type: 'Placeholder', placeholderType: 'Body', name: 'Content 2', text: '' }),
    ]
  }

  function liveSlides(): MockPptSlide[] {
    return state.slides.filter((s) => !(s as { deleted?: boolean }).deleted)
  }

  function slideIndex(slide: MockPptSlide): number {
    return liveSlides().indexOf(slide)
  }

  async function run<T>(cb: (context: unknown) => Promise<T>): Promise<T> {
    const pending: Array<() => void> = []

    const fontProxy = (sink: MockPptFont) =>
      new Proxy({} as MockPptFont, {
        set: (_t, key, value) => {
          sink[String(key) as keyof MockPptFont] = value as never
          return true
        },
        get: (_t, key) =>
          key === 'load' ? () => undefined : sink[String(key) as keyof MockPptFont],
      })

    const paragraphProxy = (target: {
      alignmentSink: { alignment?: string | null }
      levelSink: { level?: number }
      bulletSink: { bullet?: boolean }
    }) => ({
      get horizontalAlignment() {
        return target.alignmentSink.alignment ?? null
      },
      set horizontalAlignment(v: string | null) {
        target.alignmentSink.alignment = v
      },
      get indentLevel() {
        return target.levelSink.level ?? 0
      },
      set indentLevel(v: number) {
        target.levelSink.level = v
      },
      bulletFormat: {
        get visible() {
          return target.bulletSink.bullet ?? false
        },
        set visible(v: boolean) {
          target.bulletSink.bullet = v
        },
        load: () => undefined,
      },
      load: () => undefined,
    })

    function makeRangeProxy(
      record: MockPptRangeRecord,
      _shape: MockPptShape | null,
      onSetText?: (text: string) => void,
      paragraphTarget: MockPptRangeRecord | MockPptShape = record,
    ) {
      const range: Record<string, unknown> = {
        load: () => undefined,
        get text() {
          return record.text
        },
        set text(v: string) {
          record.text = v
          onSetText?.(v)
        },
        font: fontProxy(record.font),
        paragraphFormat: paragraphProxy({
          alignmentSink: paragraphTarget,
          levelSink: paragraphTarget,
          bulletSink: paragraphTarget,
        }),
        getSubstring: (start: number, length?: number) => {
          const text = record.text.slice(start, length === undefined ? undefined : start + length)
          const sub: MockPptRangeRecord = { text, font: {} }
          state.ranges.push(sub)
          return makeRangeProxy(sub, _shape)
        },
        setHyperlink: (options?: { address?: string }) => {
          state.hyperlinks.push({ text: record.text, url: String(options?.address ?? '') })
          return { load: () => undefined }
        },
        get isNullObject() {
          return false
        },
      }
      return range
    }

    function textFrameProxy(shape: MockPptShape) {
      const record: MockPptRangeRecord = {
        text: shape.text,
        font: shape.font,
        alignment: shape.alignment,
        level: shape.level,
        bullet: shape.bullet,
      }
      state.ranges.push(record)
      const range = makeRangeProxy(
        record,
        shape,
        (text) => {
          shape.text = text
          record.text = text
        },
        shape,
      )
      return {
        load: () => undefined,
        get isNullObject() {
          return false
        },
        textRange: range,
        hasText: shape.text.length > 0,
        getParentShape: () => shapeProxy(shape),
      }
    }

    function nullTextFrame() {
      // What `getTextFrameOrNullObject` hands back for a shape with no text
      // frame: a real object, not a throw like the plain `textFrame` getter
      // below. The scan queues a text load against it and only reads
      // `isNullObject` after the sync.
      return {
        load: () => undefined,
        isNullObject: true,
        textRange: { load: () => undefined, isNullObject: true, text: '' },
      }
    }

    function cellProxy(shape: MockPptShape, row: number, col: number) {
      const table = shape.table!
      const key = `${row},${col}`
      shape.cellFonts ??= {}
      shape.cellAlignment ??= {}
      shape.cellLevel ??= {}
      shape.cellFonts[key] ??= {}
      shape.cellAlignment[key] ??= 'Left'
      shape.cellLevel[key] ??= 0
      const cellTarget = {
        text: table.values[row]?.[col] ?? '',
        font: shape.cellFonts[key],
        alignment: shape.cellAlignment[key],
        level: shape.cellLevel[key],
      }
      const cell = {
        load: () => undefined,
        get text() {
          return cellTarget.text
        },
        set text(v: string) {
          cellTarget.text = v
          if (!table.values[row]) table.values[row] = []
          table.values[row][col] = v
        },
        font: fontProxy(cellTarget.font),
        get horizontalAlignment() {
          return shape.cellAlignment![key]
        },
        set horizontalAlignment(v: string | null) {
          shape.cellAlignment![key] = v
        },
        get indentLevel() {
          return shape.cellLevel![key]
        },
        set indentLevel(v: number) {
          shape.cellLevel![key] = v
        },
        get isNullObject() {
          return false
        },
      }
      return cell
    }

    function tableProxy(shape: MockPptShape) {
      const table = shape.table!
      return {
        load: () => undefined,
        get rowCount() {
          return table.rowCount
        },
        get columnCount() {
          return table.columnCount
        },
        get values() {
          return table.values.map((row) => [...row])
        },
        getCellOrNullObject: (row: number, col: number) => cellProxy(shape, row, col),
        getShape: () => shapeProxy(shape),
        styleSettings: {
          load: () => undefined,
          set isFirstRowHighlighted(v: boolean) {
            state.tableStyles.push({ firstRowHighlighted: v })
          },
          get isFirstRowHighlighted() {
            return false
          },
        },
      }
    }

    function shapeProxy(shape: MockPptShape) {
      const shapeRef: Record<string, unknown> = {
        load: () => undefined,
        get id() {
          return shape.id
        },
        get name() {
          return shape.name
        },
        set name(v: string) {
          shape.name = v
        },
        get type() {
          return shape.type
        },
        get left() {
          return shape.left
        },
        set left(v: number) {
          shape.left = v
        },
        get top() {
          return shape.top
        },
        set top(v: number) {
          shape.top = v
        },
        get width() {
          return shape.width
        },
        set width(v: number) {
          shape.width = v
        },
        get height() {
          return shape.height
        },
        set height(v: number) {
          shape.height = v
        },
        get altTextDescription() {
          return shape.altTextDescription ?? ''
        },
        set altTextDescription(v: string) {
          shape.altTextDescription = v
        },
        get altTextTitle() {
          return shape.altTextTitle ?? ''
        },
        set altTextTitle(v: string) {
          shape.altTextTitle = v
        },
        get placeholderFormat() {
          return {
            load: () => undefined,
            get type() {
              return shape.placeholderType ?? null
            },
          }
        },
        // office-js#6906: reading textFrame of a table throws, and so does a
        // picture or a line. Reproducing that is the point of the mock.
        get textFrame() {
          if (shape.type === 'Table' || shape.type === 'Image' || shape.type === 'Line') {
            throw new Error('InvalidArgument: the shape does not support a text frame')
          }
          return textFrameProxy(shape)
        },
        getTextFrameOrNullObject: () => {
          if (shape.type === 'Table' || shape.type === 'Image' || shape.type === 'Line') {
            return nullTextFrame()
          }
          return textFrameProxy(shape)
        },
        getTable: () => {
          if (shape.type !== 'Table' || !shape.table) {
            throw new Error('InvalidArgument: the shape is not a table')
          }
          return tableProxy(shape)
        },
        // Like every other version-gated API here, always present: it is the
        // adapter's requirement check that refuses to call it on an old build.
        getImageAsBase64: (options?: { width?: number; height?: number }) => {
          const owner = state.slides.find((candidate) => candidate.shapes.includes(shape))
          state.imageRenders.push({
            slide: owner ? slideIndex(owner) : -1,
            shape: owner ? owner.shapes.indexOf(shape) : -1,
            width: options?.width,
          })
          return { value: TINY_PNG_BASE64 }
        },
        fill: {
          load: () => undefined,
          setSolidColor: (color: string) => {
            shape.fill = { ...shape.fill, solid: color }
          },
          setImage: (data: string) => {
            shape.fill = { ...shape.fill, image: data }
          },
        },
        lineFormat: {
          load: () => undefined,
          get color() {
            return shape.line?.color ?? ''
          },
          set color(v: string) {
            shape.line = { ...shape.line, color: v }
          },
          get weight() {
            return shape.line?.weight ?? 1
          },
          set weight(v: number) {
            shape.line = { ...shape.line, weight: v }
          },
          get visible() {
            return shape.line?.visible ?? true
          },
          set visible(v: boolean) {
            shape.line = { ...shape.line, visible: v }
          },
        },
        delete: () => {
          pending.push(() => {
            shape.deleted = true
            const owner = state.slides.find((candidate) => candidate.shapes.includes(shape))
            const at = owner ? owner.shapes.indexOf(shape) : -1
            if (at >= 0) owner!.shapes.splice(at, 1)
          })
        },
      }
      return shapeRef
    }

    function shapesCollection(slideRef: MockPptSlide) {
      return {
        load: () => undefined,
        get items() {
          return slideRef.shapes.map(shapeProxy)
        },
        getCount: () => ({ value: slideRef.shapes.length }),
        getItemAt: (index: number) => shapeProxy(slideRef.shapes[index]),
        addTextBox: (text: string, options?: Record<string, number>) => {
          const created = makeShape({
            type: 'TextBox',
            name: `TextBox ${state.nextId}`,
            text,
            left: options?.left,
            top: options?.top,
            width: options?.width,
            height: options?.height,
          })
          pending.push(() => slideRef.shapes.push(created))
          return shapeProxy(created)
        },
        addGeometricShape: (type: string, options?: Record<string, number>) => {
          const created = makeShape({
            type: 'GeometricShape',
            name: `${type} ${state.nextId}`,
            left: options?.left,
            top: options?.top,
            width: options?.width,
            height: options?.height,
          })
          pending.push(() => slideRef.shapes.push(created))
          return shapeProxy(created)
        },
        addLine: (_connector?: string, options?: Record<string, number>) => {
          const created = makeShape({
            type: 'Line',
            name: `Line ${state.nextId}`,
            left: options?.left,
            top: options?.top,
            width: options?.width ?? 200,
            height: options?.height ?? 0,
          })
          pending.push(() => slideRef.shapes.push(created))
          return shapeProxy(created)
        },
        addTable: (rowCount: number, columnCount: number, options?: Record<string, unknown>) => {
          const values = (options?.values as string[][] | undefined) ?? []
          const grid = Array.from({ length: rowCount }, (_, r) =>
            Array.from({ length: columnCount }, (_, c) => values[r]?.[c] ?? ''),
          )
          const created = makeShape({
            type: 'Table',
            name: `Table ${state.nextId}`,
            left: options?.left as number | undefined,
            top: options?.top as number | undefined,
            width: options?.width as number | undefined,
            height: options?.height as number | undefined,
            table: { rowCount, columnCount, values: grid },
          })
          pending.push(() => slideRef.shapes.push(created))
          return shapeProxy(created)
        },
      }
    }

    function backgroundProxy(slideRef: MockPptSlide) {
      const index = slideIndex(slideRef)
      return {
        load: () => undefined,
        fill: {
          load: () => undefined,
          get type() {
            return 'Solid'
          },
          setSolidFill: (options?: { color?: string }) => {
            state.backgrounds.push({ slide: index, type: 'solid', color: options?.color })
          },
          setGradientFill: (options?: { type?: string }) => {
            state.backgrounds.push({ slide: index, type: 'gradient', gradientType: options?.type })
          },
          setPatternFill: (options?: {
            pattern?: string
            foregroundColor?: string
            backgroundColor?: string
          }) => {
            state.backgrounds.push({
              slide: index,
              type: 'pattern',
              pattern: options?.pattern,
              foregroundColor: options?.foregroundColor,
              backgroundColor: options?.backgroundColor,
            })
          },
          setPictureOrTextureFill: (options?: { imageBase64?: string }) => {
            state.backgrounds.push({ slide: index, type: 'picture', image: options?.imageBase64 })
          },
        },
      }
    }

    function slideProxy(slideRef: MockPptSlide) {
      return {
        load: () => undefined,
        get id() {
          return slideRef.id
        },
        get index() {
          return slideIndex(slideRef)
        },
        shapes: shapesCollection(slideRef),
        background: backgroundProxy(slideRef),
        layout: {
          load: () => undefined,
          id: 'layout-content',
          name: 'Title and Content',
          type: 'Text',
        },
        moveTo: (slideIndex: number) => {
          pending.push(() => {
            const at = state.slides.indexOf(slideRef)
            if (at < 0) return
            const to = Math.max(0, Math.min(slideIndex, state.slides.length - 1))
            state.slides.splice(at, 1)
            state.slides.splice(to, 0, slideRef)
            state.moves.push({ id: slideRef.id, to })
          })
        },
        getImageAsBase64: (options?: { width?: number; height?: number }) => {
          state.imageRenders.push({ slide: slideIndex(slideRef), width: options?.width })
          return { value: TINY_PNG_BASE64 }
        },
        delete: () => {
          pending.push(() => {
            ;(slideRef as { deleted?: boolean }).deleted = true
            const at = state.slides.indexOf(slideRef)
            if (at >= 0) state.slides.splice(at, 1)
          })
        },
      }
    }

    const slidesCollection = {
      load: () => undefined,
      get items() {
        return liveSlides().map(slideProxy)
      },
      getCount: () => ({ value: liveSlides().length }),
      getItemAt: (index: number) => slideProxy(liveSlides()[index]),
      add: (options?: { layoutId?: string }) => {
        state.addSlideCalls++
        pending.push(() => {
          state.slides.push({
            id: `slide-${state.nextSlideId++}`,
            shapes: shapesForLayout(options?.layoutId),
          })
        })
      },
      exportAsBase64Presentation: (values: Array<string | { id: string }>) => {
        state.exportedSlides++
        const id = typeof values[0] === 'string' ? values[0] : values[0]?.id
        return { value: `EXPORTED:${id ?? 'unknown'}` }
      },
    }

    const presentation = {
      slides: slidesCollection,
      pageSetup: {
        load: () => undefined,
        get slideWidth() {
          return state.pageSize.width
        },
        set slideWidth(v: number) {
          state.pageSize.width = v
        },
        get slideHeight() {
          return state.pageSize.height
        },
        set slideHeight(v: number) {
          state.pageSize.height = v
        },
      },
      slideMasters: {
        load: () => undefined,
        get items() {
          return [
            {
              load: () => undefined,
              layouts: {
                load: () => undefined,
                get items() {
                  return layouts.map((l) => ({ ...l, load: () => undefined }))
                },
              },
            },
          ]
        },
      },
      getSelectedTextRangeOrNullObject: () => {
        const text = state.selectionText
        const record: MockPptRangeRecord = { text, font: {} }
        state.ranges.push(record)
        const range = makeRangeProxy(record, null)
        range.isNullObject = !text.trim()
        return range
      },
      getSelectedSlides: () => ({
        load: () => undefined,
        get items() {
          const current = liveSlides()[state.selectionSlide] ?? liveSlides()[0]
          return current ? [slideProxy(current)] : []
        },
      }),
      insertSlidesFromBase64: (base64: string, options?: { targetSlideId?: string }) => {
        state.insertedBase64.push(base64)
        pending.push(() => {
          const at = state.slides.findIndex((s) => s.id === options?.targetSlideId)
          const source = at >= 0 ? state.slides[at] : state.slides[state.slides.length - 1]
          if (!source) return
          const clone: MockPptSlide = {
            id: `slide-${state.nextSlideId++}`,
            shapes: source.shapes.map((s) => ({
              ...s,
              id: `shape-${state.nextId++}`,
              table: s.table
                ? { ...s.table, values: s.table.values.map((r) => [...r]) }
                : undefined,
              font: { ...s.font },
            })),
          }
          state.slides.splice(at + 1, 0, clone)
        })
      },
    }

    const context = {
      presentation,
      sync: async () => {
        for (const op of pending.splice(0)) op()
      },
    }
    try {
      return await cb(context)
    } finally {
      for (const op of pending.splice(0)) op()
    }
  }

  ;(globalThis as Record<string, unknown>).PowerPoint = { run }
  ;(globalThis as Record<string, unknown>).Office = {
    context: {
      requirements: {
        isSetSupported: (name: string, version?: string) =>
          name === 'PowerPointApi' && versionAtLeast(state.requirementVersion, version ?? '1.0'),
      },
      document: {
        getSelectedDataAsync: (_coercion: string, callback: (result: unknown) => void) =>
          callback({ status: 'succeeded', value: state.selectionText }),
      },
      officeTheme: { bodyBackgroundColor: '#FFFFFF' },
    },
    CoercionType: { Text: 'text' },
    AsyncResultStatus: { Succeeded: 'succeeded' },
  }

  return state
}
