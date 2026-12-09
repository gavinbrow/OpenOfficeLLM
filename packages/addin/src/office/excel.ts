// Excel host adapter (P4.11–P4.16).
//
// The sampling logic is the load-bearing part. A used range of 100k rows
// serialized in full is both unusable as context and a guaranteed context-length
// error, so anything past a threshold is sent as header + head + tail + inferred
// column types + the true row count. The row count matters more than it looks:
// without it a model happily reports the sample's sum as the sheet's total.

import type { ColumnSchema, ContextScope, DocumentContext, Edit } from '@openofficellm/shared'
import {
  estimateTokens,
  type ApplyResult,
  type HostAdapter,
  type SearchHit,
  type SnapshotPayload,
} from '@openofficellm/ui'

/** Rows sent verbatim before sampling kicks in. */
const FULL_ROW_LIMIT = 200
/** Body rows from each end once sampling is active (the head also carries the
 *  header row). */
const SAMPLE_HEAD = 60
const SAMPLE_TAIL = 20
/** Hard ceiling on cells read in one go, whatever the row count. */
const MAX_CELLS = 40_000

function cellToString(v: unknown): string {
  if (v === null || v === undefined) return ''
  if (typeof v === 'string') return v
  if (typeof v === 'number' || typeof v === 'boolean') return String(v)
  return String(v)
}

/** CSV row with the minimum quoting that survives a round trip. */
function toCsvRow(values: unknown[]): string {
  return values
    .map((v) => {
      const s = cellToString(v)
      return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s
    })
    .join(',')
}

function inferType(values: unknown[]): ColumnSchema['type'] {
  const present = values.filter((v) => v !== null && v !== undefined && v !== '')
  if (present.length === 0) return 'null'
  let numbers = 0
  let booleans = 0
  let dates = 0
  for (const v of present) {
    if (typeof v === 'number') {
      numbers++
      continue
    }
    if (typeof v === 'boolean') {
      booleans++
      continue
    }
    const s = String(v)
    if (/^\d{4}-\d{2}-\d{2}/.test(s) || /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(s)) dates++
  }
  if (numbers === present.length) return 'number'
  if (booleans === present.length) return 'boolean'
  if (dates === present.length) return 'date'
  if (numbers > 0 && numbers < present.length) return 'string' // mixed
  return 'string'
}

function buildSchema(header: unknown[], rows: unknown[][]): ColumnSchema[] {
  return header.map((name, col) => {
    const column = rows.map((r) => r[col])
    return {
      name: cellToString(name) || `Column ${col + 1}`,
      type: inferType(column),
      sampleValues: column
        .filter((v) => v !== null && v !== undefined && v !== '')
        .slice(0, 3)
        .map((v) => cellToString(v)),
    }
  })
}

export class ExcelAdapter implements HostAdapter {
  readonly host = 'excel' as const

  async getContext(scope: ContextScope): Promise<DocumentContext> {
    if (scope === 'none') {
      return { host: 'excel', scope, text: '', tokenEstimate: 0 }
    }

    return Excel.run(async (context) => {
      const workbook = context.workbook
      const sheets = workbook.worksheets
      sheets.load('items/name')
      const sheet = sheets.getActiveWorksheet()
      sheet.load('name')

      const selected = workbook.getSelectedRange()
      selected.load('address,rowCount,columnCount')
      await context.sync()

      const outline = [
        `Active sheet: ${sheet.name}`,
        `Sheets: ${sheets.items.map((s) => s.name).join(', ')}`,
        `Selection: ${selected.address}`,
      ].join('\n')

      // A one-cell selection is a cursor position, not a chosen range. Treating
      // it as the context would answer questions about a single cell when the
      // user meant the table they are sitting in.
      const meaningfulSelection = selected.rowCount * selected.columnCount > 1
      const target = scope === 'range' && meaningfulSelection ? selected : sheet.getUsedRange(true)

      target.load('address,rowCount,columnCount,rowIndex,columnIndex')
      await context.sync()

      const totalRows = target.rowCount ?? 0
      const totalCols = target.columnCount ?? 0
      if (totalRows === 0 || totalCols === 0) {
        return {
          host: 'excel' as const,
          scope,
          text: '',
          outline,
          totalRows: 0,
          tokenEstimate: estimateTokens(outline),
        }
      }

      const sampled = totalRows > FULL_ROW_LIMIT || totalRows * totalCols > MAX_CELLS
      let headerRow: unknown[] = []
      let bodyRows: unknown[][] = []
      let tailRows: unknown[][] = []
      let formulaRows: unknown[][] = []
      let headRowCount = totalRows
      let tailRowCount = 0
      let omittedRows = 0

      if (!sampled) {
        target.load('values,formulas')
        await context.sync()
        const values = (target.values ?? []) as unknown[][]
        headerRow = values[0] ?? []
        bodyRows = values.slice(1)
        formulaRows = (target.formulas ?? []) as unknown[][]
      } else {
        // Read only the slices we will actually send. Loading the full range and
        // slicing in JS defeats the point — the cost is in the marshalling.
        //
        // The head is the header plus SAMPLE_HEAD body rows, clamped to the
        // sheet. The tail starts at or below the head, so a wide-but-short
        // sheet (many columns, few rows) can never send the same rows twice.
        headRowCount = Math.min(totalRows, SAMPLE_HEAD + 1)
        const head = target.getRow(0).getResizedRange(headRowCount - 1, 0)
        const tailStart = Math.max(headRowCount, totalRows - SAMPLE_TAIL)
        tailRowCount = totalRows - tailStart
        const tail =
          tailRowCount > 0 ? target.getRow(tailStart).getResizedRange(tailRowCount - 1, 0) : null
        head.load('values,formulas')
        tail?.load('values')
        await context.sync()
        const headValues = (head.values ?? []) as unknown[][]
        headerRow = headValues[0] ?? []
        bodyRows = headValues.slice(1)
        formulaRows = (head.formulas ?? []) as unknown[][]
        if (tail) tailRows = (tail.values ?? []) as unknown[][]
        omittedRows = totalRows - headRowCount - tailRowCount
      }

      // A row of ellipses marks the rows the sample skipped. It is a visual
      // separator, not data, so it must never reach the schema.
      const csvRows =
        omittedRows > 0 ? [...bodyRows, ['…'], ...tailRows] : [...bodyRows, ...tailRows]
      const csv = [toCsvRow(headerRow), ...csvRows.map((r) => toCsvRow(r))].join('\n')

      // Formulas are the interesting part of a spreadsheet and values alone
      // hide them. Include the distinct ones seen in the sample. Row 0 here is
      // the range's first row, not the sheet's, so offset by the range origin
      // to report an address the model can use against the sheet.
      const baseRow = target.rowIndex ?? 0
      const baseCol = target.columnIndex ?? 0
      const formulas = new Set<string>()
      formulaRows.forEach((row, rIdx) => {
        row.forEach((f, cIdx) => {
          const s = cellToString(f)
          if (s.startsWith('=')) {
            formulas.add(`${columnLetter(baseCol + cIdx)}${baseRow + rIdx + 1}: ${s}`)
          }
        })
      })
      const formulaNote =
        formulas.size > 0
          ? `\n\nFormulas in the sampled rows:\n${[...formulas].slice(0, 40).join('\n')}`
          : ''

      const rangeNote =
        sampled && omittedRows > 0
          ? `\n\n[showing the first ${headRowCount} rows and the last ${tailRowCount} of ${totalRows} total]`
          : ''

      const text = `Range ${target.address}\n${csv}${formulaNote}${rangeNote}`
      return {
        host: 'excel' as const,
        scope,
        text,
        outline,
        schema: buildSchema(headerRow, [...bodyRows, ...tailRows]),
        totalRows,
        tokenEstimate: estimateTokens(text),
      }
    })
  }

  async applyEdits(edits: Edit[]): Promise<ApplyResult> {
    if (edits.length === 0) return { ok: true, summary: 'No changes to apply.' }

    return Excel.run(async (context) => {
      // Pass 1 — resolve every target and validate every edit. Reads and syncs
      // only: Excel flushes queued commands when the run callback resolves, so
      // returning { ok: false } from the applying loop would still commit the
      // earlier edits (and a mid-batch sync would commit them even sooner).
      // Nothing is queued until every edit has passed validation.
      const plans: ExcelEditPlan[] = []
      for (const edit of edits) {
        const planned = await planEdit(context, edit)
        if ('error' in planned) return { ok: false, summary: planned.error }
        plans.push(planned)
      }

      // Pass 2 — queue every mutation and flush once, so the batch is one undo
      // record.
      const applied: string[] = []
      for (const plan of plans) {
        plan.apply()
        applied.push(plan.summary)
      }
      await context.sync()
      return { ok: true, summary: `Applied: ${applied.join('; ')}.` }
    })
  }

  async snapshot(): Promise<SnapshotPayload> {
    return Excel.run(async (context) => {
      // A run may touch any sheet, not just the active one, so the snapshot
      // covers every worksheet's used range. Capture point is before the first
      // tool call, when nothing has changed yet.
      const worksheets = context.workbook.worksheets
      worksheets.load('items/name')
      await context.sync()

      const captures = worksheets.items.map((sheet) => {
        const used = sheet.getUsedRange(true)
        used.load('address,values,formulas,rowCount,columnCount')
        return { sheet, used }
      })
      await context.sync()

      const sheets: SheetSnapshot[] = captures.map(({ sheet, used }) => ({
        name: sheet.name,
        address: used.address,
        values: (used.values ?? []) as unknown[][],
        formulas: (used.formulas ?? []) as unknown[][],
        rowCount: used.rowCount ?? 0,
        columnCount: used.columnCount ?? 0,
      }))
      const cells = sheets.reduce((total, s) => total + s.rowCount * s.columnCount, 0)

      return {
        id: `snap_${Date.now().toString(36)}`,
        host: 'excel' as const,
        createdAt: new Date().toISOString(),
        sizeBytes: cells * 16,
        data: { kind: 'workbook' as const, sheets },
      }
    })
  }

  async restore(snapshot: SnapshotPayload): Promise<void> {
    const data = snapshot.data as SnapshotData
    const sheets = snapshotSheets(data)
    if (!sheets) throw new Error('Snapshot cannot be restored.')
    await Excel.run(async (context) => {
      for (const saved of sheets) {
        const sheet = context.workbook.worksheets.getItem(saved.name)
        // Clear whatever the run left behind first: a run can add cells outside
        // the region captured before it, and writing the old formulas back over
        // a larger used range would leave those additions in place.
        sheet.getUsedRange(true).clear('Contents')
        if (saved.address && saved.formulas.length > 0) {
          // Restore formulas rather than values: writing back computed values
          // would turn every formula in the range into a literal.
          sheet.getRange(saved.address).formulas = saved.formulas as string[][]
        }
      }
      await context.sync()
    })
  }

  async search(query: string, limit = 20): Promise<SearchHit[]> {
    if (!query.trim()) return []
    return Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet()
      const used = sheet.getUsedRange(true)
      used.load('values,address,rowIndex,columnIndex')
      await context.sync()
      const values = (used.values ?? []) as unknown[][]
      const needle = query.toLowerCase()
      const hits: SearchHit[] = []
      const baseRow = used.rowIndex ?? 0
      const baseCol = used.columnIndex ?? 0
      for (let r = 0; r < values.length && hits.length < limit; r++) {
        for (let c = 0; c < values[r].length && hits.length < limit; c++) {
          const s = cellToString(values[r][c])
          if (s && s.toLowerCase().includes(needle)) {
            hits.push({
              location: `${columnLetter(baseCol + c)}${baseRow + r + 1}`,
              text: s.slice(0, 300),
            })
          }
        }
      }
      return hits
    })
  }
}

/** One worksheet's captured state. Formulas carry literal cells too (Excel
 *  returns the value for a non-formula cell), so restoring them restores the
 *  range's contents in one write. `values` is kept for size estimation and as a
 *  fallback for older snapshots. */
interface SheetSnapshot {
  name: string
  address: string
  values: unknown[][]
  formulas: unknown[][]
  rowCount: number
  columnCount: number
}

interface SnapshotData {
  kind?: string
  sheets?: SheetSnapshot[]
  /** Shape used before snapshots covered the whole workbook. */
  sheet?: string
  address?: string
  values?: unknown[][]
  formulas?: unknown[][]
}

/** Normalize a stored snapshot payload. Snapshots are in-memory only, but a
 *  pane can outlive an upgrade mid-session, so the single-sheet shape is still
 *  accepted. */
function snapshotSheets(data: SnapshotData): SheetSnapshot[] | null {
  if (data?.kind === 'workbook' && Array.isArray(data.sheets)) return data.sheets
  if (
    data?.kind === 'range' &&
    typeof data.sheet === 'string' &&
    typeof data.address === 'string'
  ) {
    const formulas = data.formulas ?? []
    return [
      {
        name: data.sheet,
        address: data.address,
        values: data.values ?? [],
        formulas,
        rowCount: formulas.length,
        columnCount: formulas[0]?.length ?? 0,
      },
    ]
  }
  return null
}

/** A validated Excel edit: its targets resolved, its mutations queued only by
 *  `apply`. */
interface ExcelEditPlan {
  summary: string
  apply: () => void
}

/**
 * Validate one edit and capture what applying it will do.
 *
 * This function may read and sync, but must never queue a mutation: the caller
 * validates every edit in the batch first, so refusing one leaves the sheet
 * untouched. The caller owns the single trailing sync that makes the batch one
 * undo record.
 */
async function planEdit(
  context: Excel.RequestContext,
  edit: Edit,
): Promise<ExcelEditPlan | { error: string }> {
  switch (edit.kind) {
    case 'setCellValues': {
      const sheet = resolveSheet(context, edit.sheet)
      for (const cell of edit.cells) {
        if (!isValidAddress(cell.cell)) {
          return { error: `Invalid cell address: ${cell.cell}` }
        }
      }
      const writes = edit.cells.map((cell) => ({ range: sheet.getRange(cell.cell), cell }))
      return {
        summary: `set ${edit.cells.length} value(s) on ${edit.sheet || 'the active sheet'}`,
        apply: () => {
          for (const { range, cell } of writes) range.values = [[cell.value]]
        },
      }
    }
    case 'setCellFormulas': {
      const sheet = resolveSheet(context, edit.sheet)
      // Refuse to clobber an existing formula unless the model is overwriting
      // the same cell it just read (P4.16). This read happens before any
      // mutation is queued, so a refusal applies nothing.
      const targets = edit.cells.filter((c) => isValidAddress(c.cell))
      if (targets.length !== edit.cells.length) {
        return { error: 'One or more cell addresses were invalid.' }
      }
      const ranges = targets.map((c) => {
        const r = sheet.getRange(c.cell)
        r.load('formulas')
        return r
      })
      await context.sync()
      const clobbered = ranges
        .map((r, i) => ({
          addr: targets[i].cell,
          existing: cellToString(r.formulas?.[0]?.[0]),
        }))
        .filter((x) => x.existing.startsWith('='))
      if (clobbered.length > 0) {
        return {
          error: `Refused: ${clobbered
            .map((c) => `${c.addr} already contains ${c.existing}`)
            .join(', ')}. Ask the user to confirm before overwriting existing formulas.`,
        }
      }
      return {
        summary: `wrote ${targets.length} formula(s)`,
        apply: () => {
          targets.forEach((c, i) => {
            ranges[i].formulas = [[c.formula]]
          })
        },
      }
    }
    case 'applyFormatting': {
      const sheet = context.workbook.worksheets.getActiveWorksheet()
      if (!isValidAddress(edit.rangeId)) {
        return { error: `Invalid range: ${edit.rangeId}` }
      }
      const range = sheet.getRange(edit.rangeId)
      const f = edit.formatting as Record<string, unknown>
      return {
        summary: `formatted ${edit.rangeId}`,
        apply: () => {
          if (typeof f.bold === 'boolean') range.format.font.bold = f.bold
          if (typeof f.italic === 'boolean') range.format.font.italic = f.italic
          if (typeof f.color === 'string') range.format.font.color = f.color
          if (typeof f.fill === 'string') range.format.fill.color = f.fill
          if (typeof f.numberFormat === 'string') {
            range.numberFormat = [[f.numberFormat]]
          }
        },
      }
    }
    default:
      return { error: `${edit.kind} is not supported in Excel.` }
  }
}

function resolveSheet(context: Excel.RequestContext, name?: string): Excel.Worksheet {
  if (name && name.trim()) return context.workbook.worksheets.getItem(name)
  return context.workbook.worksheets.getActiveWorksheet()
}

/** A1, $B$2, A1:C10, Sheet-less only — the sheet comes from the edit. */
function isValidAddress(addr: string): boolean {
  return /^\$?[A-Za-z]{1,3}\$?\d{1,7}(:\$?[A-Za-z]{1,3}\$?\d{1,7})?$/.test(addr.trim())
}

export function columnLetter(index: number): string {
  let n = index
  let out = ''
  do {
    out = String.fromCharCode(65 + (n % 26)) + out
    n = Math.floor(n / 26) - 1
  } while (n >= 0)
  return out
}
