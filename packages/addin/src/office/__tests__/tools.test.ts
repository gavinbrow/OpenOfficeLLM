import { describe, it, expect, vi, afterEach } from 'vitest'
import type { Edit } from '@openofficellm/shared'
import { executeDocumentTool, toolCatalog, isWriteTool } from '../tools'
import type { ApplyResult, HostAdapter } from '@openofficellm/ui'
import { uploadAttachment, getAttachmentBytes } from '@openofficellm/ui'
import { installPowerPointMock, uninstallOfficeMocks, TINY_PNG_BASE64 } from './mockOffice'

// read_image uploads its render and add_image fetches an attachment back,
// both through the UI package. Only those two calls are replaced; the rest of
// the module stays as the tools under test see it.
vi.mock('@openofficellm/ui', async (importOriginal) => {
  const actual = await importOriginal<typeof import('@openofficellm/ui')>()
  return {
    ...actual,
    uploadAttachment: vi.fn(async (file: File) => ({
      id: `att-${file.name}`,
      fileName: file.name,
      kind: 'image' as const,
      mimeType: file.type,
      tokenEstimate: 0,
    })),
    getAttachmentBytes: vi.fn(async (_id: string) => ({
      buffer: Uint8Array.from(atob(TINY_PNG_BASE64), (c) => c.charCodeAt(0)).buffer,
      mimeType: 'image/png',
    })),
  }
})

afterEach(() => uninstallOfficeMocks())

/** A recording stand-in for a host adapter. */
function fakeAdapter(overrides: Partial<HostAdapter> = {}) {
  const applied: Edit[][] = []
  const adapter: HostAdapter = {
    host: 'word',
    getContext: vi.fn(async (scope) => ({
      host: 'word' as const,
      scope,
      text: `context for ${scope}`,
      outline: 'OUTLINE',
      tokenEstimate: 5,
    })),
    applyEdits: vi.fn(async (edits: Edit[]): Promise<ApplyResult> => {
      applied.push(edits)
      return { ok: true, summary: 'applied' }
    }),
    snapshot: vi.fn(),
    restore: vi.fn(),
    search: vi.fn(async () => [{ location: '3', text: 'a hit' }]),
    ...overrides,
  } as HostAdapter
  return { adapter, applied }
}

function ctx(mode: 'propose' | 'direct' | 'agentic', adapter: HostAdapter) {
  const proposed: Array<{ edit: Edit; description: string }> = []
  return {
    toolCtx: {
      adapter,
      mode,
      propose: (edit: Edit, description: string) => proposed.push({ edit, description }),
    },
    proposed,
  }
}

describe('toolCatalog', () => {
  it('offers Word tools in Word and Excel tools in Excel', () => {
    const word = toolCatalog('word', true).map((t) => t.name)
    const excel = toolCatalog('excel', true).map((t) => t.name)
    expect(word).toContain('replace_selection')
    expect(word).not.toContain('write_formula')
    expect(excel).toContain('write_formula')
    expect(excel).not.toContain('replace_selection')
  })

  // A model that can rewrite what it cannot read is strictly worse than one
  // that can do neither.
  it('withholds write tools when writes are not allowed', () => {
    const names = toolCatalog('word', false).map((t) => t.name)
    expect(names).toContain('read_document')
    expect(names.some(isWriteTool)).toBe(false)
  })

  it('offers nothing outside Office', () => {
    expect(toolCatalog('none', true)).toEqual([])
  })

  it('gives every tool a real parameter schema', () => {
    for (const tool of [...toolCatalog('word', true), ...toolCatalog('excel', true)]) {
      expect(tool.parameters.type).toBe('object')
      expect(tool.description.length).toBeGreaterThan(10)
    }
  })
})

describe('read tools', () => {
  it('read_document returns the outline and body', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool('read_document', '{}', ctx('propose', adapter).toolCtx)
    expect(out.isError).toBe(false)
    expect(out.content).toContain('OUTLINE')
    expect(out.content).toContain('context for document')
  })

  it('search_document requires a query', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool('search_document', '{}', ctx('propose', adapter).toolCtx)
    expect(out.isError).toBe(true)
    expect(out.content).toContain('query')
  })

  it('search_document formats hits with their locations', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool(
      'search_document',
      '{"query":"freight"}',
      ctx('propose', adapter).toolCtx,
    )
    expect(out.content).toContain('[3] a hit')
  })
})

describe('edit modes', () => {
  it('propose stages the edit and does NOT touch the document', async () => {
    const { adapter, applied } = fakeAdapter()
    const c = ctx('propose', adapter)
    const out = await executeDocumentTool('replace_selection', '{"text":"tightened"}', c.toolCtx)
    expect(applied).toHaveLength(0)
    expect(c.proposed).toHaveLength(1)
    expect(c.proposed[0].edit).toEqual({ kind: 'replaceSelection', text: 'tightened' })
    expect(out.isError).toBe(false)
  })

  // The model must not tell the user it changed the document when it has not.
  it('propose tells the model nothing has been applied', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool(
      'replace_selection',
      '{"text":"x"}',
      ctx('propose', adapter).toolCtx,
    )
    expect(out.content).toMatch(/NOT been applied/i)
  })

  it('direct applies immediately', async () => {
    const { adapter, applied } = fakeAdapter()
    const c = ctx('direct', adapter)
    await executeDocumentTool('replace_selection', '{"text":"now"}', c.toolCtx)
    expect(c.proposed).toHaveLength(0)
    expect(applied).toEqual([[{ kind: 'replaceSelection', text: 'now' }]])
  })

  it('agentic applies immediately', async () => {
    const { adapter, applied } = fakeAdapter()
    await executeDocumentTool('replace_selection', '{"text":"go"}', ctx('agentic', adapter).toolCtx)
    expect(applied).toHaveLength(1)
  })

  it('surfaces a rejected edit as a tool error the model can read', async () => {
    const { adapter } = fakeAdapter({
      applyEdits: vi.fn(async () => ({ ok: false, summary: 'Paragraph 99 does not exist.' })),
    })
    const out = await executeDocumentTool(
      'replace_paragraph',
      '{"paragraph":99,"text":"x"}',
      ctx('direct', adapter).toolCtx,
    )
    expect(out.isError).toBe(true)
    expect(out.content).toContain('does not exist')
  })
})

describe('argument handling', () => {
  it('defaults insert_text to after the selection', async () => {
    const { adapter } = fakeAdapter()
    const c = ctx('propose', adapter)
    await executeDocumentTool('insert_text', '{"text":"tail"}', c.toolCtx)
    expect(c.proposed[0].edit).toEqual({ kind: 'insertAfter', text: 'tail' })
  })

  it('honours an explicit before position', async () => {
    const { adapter } = fakeAdapter()
    const c = ctx('propose', adapter)
    await executeDocumentTool('insert_text', '{"text":"head","position":"before"}', c.toolCtx)
    expect(c.proposed[0].edit).toEqual({ kind: 'insertBefore', text: 'head' })
  })

  // A formula without the leading = writes a text cell that looks right and
  // computes nothing.
  it('adds a missing leading = to formulas', async () => {
    const { adapter } = fakeAdapter()
    const c = ctx('propose', adapter)
    await executeDocumentTool(
      'write_formula',
      '{"cells":[{"cell":"F2","formula":"SUM(A1:A9)"}]}',
      c.toolCtx,
    )
    expect(c.proposed[0].edit).toEqual({
      kind: 'setCellFormulas',
      sheet: '',
      cells: [{ cell: 'F2', formula: '=SUM(A1:A9)' }],
    })
  })

  it('rejects malformed JSON arguments without throwing', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool(
      'replace_selection',
      'not json',
      ctx('direct', adapter).toolCtx,
    )
    expect(out.isError).toBe(true)
  })

  it('rejects a write_range with no cells', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool(
      'write_range',
      '{"cells":[]}',
      ctx('direct', adapter).toolCtx,
    )
    expect(out.isError).toBe(true)
  })

  it('reports an unknown tool rather than failing silently', async () => {
    const { adapter } = fakeAdapter()
    const out = await executeDocumentTool('do_magic', '{}', ctx('direct', adapter).toolCtx)
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Unknown tool')
  })

  // An adapter throwing must not abort the whole turn.
  it('converts an adapter exception into a tool error', async () => {
    const { adapter } = fakeAdapter({
      getContext: vi.fn(async () => {
        throw new Error('Word is busy')
      }),
    })
    const out = await executeDocumentTool('read_document', '{}', ctx('direct', adapter).toolCtx)
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Word is busy')
  })
})

/** Run a Word tool in propose mode and hand back the edit it staged. */
async function stage(tool: string, args: unknown) {
  const { adapter } = fakeAdapter()
  const c = ctx('propose', adapter)
  const out = await executeDocumentTool(tool, JSON.stringify(args), c.toolCtx)
  return { out, edit: c.proposed[0]?.edit, description: c.proposed[0]?.description }
}

describe('format_text targeting', () => {
  it('defaults to the selection', async () => {
    const { edit } = await stage('format_text', { bold: true })
    expect(edit).toEqual({
      kind: 'formatText',
      target: { kind: 'selection' },
      formatting: { bold: true },
    })
  })

  it('takes a single paragraph number', async () => {
    const { edit } = await stage('format_text', { paragraph: 3, italic: true })
    expect(edit).toMatchObject({ target: { kind: 'paragraphs', paragraphs: [3] } })
  })

  it('expands an inclusive from/to range', async () => {
    const { edit } = await stage('format_text', { from: 2, to: 5, bold: true })
    expect(edit).toMatchObject({ target: { paragraphs: [2, 3, 4, 5] } })
  })

  // A hallucinated upper bound used to allocate the whole range before the host
  // saw it, freezing the pane.
  it('refuses a paragraph range too large to allocate', async () => {
    const { out, edit } = await stage('format_text', { from: 0, to: 100_000_000, bold: true })
    expect(edit).toBeUndefined()
    expect(out.isError).toBe(true)
    expect(out.content).toContain('at most 1000')
    // The same bounded parser backs the structural tools.
    const deleted = await stage('delete_paragraph', { from: 0, to: 100_000_000 })
    expect(deleted.out.isError).toBe(true)
  })

  it('takes an explicit document scope, under either name', async () => {
    for (const args of [
      { scope: 'document', font: 'Calibri' },
      { target: 'document', font: 'Calibri' },
    ]) {
      const { edit } = await stage('format_text', args)
      expect(edit).toMatchObject({ target: { kind: 'document' } })
    }
  })

  // A phrase is the only way to reach a run of text inside a paragraph, so it
  // wins over a paragraph number sent alongside it.
  it('prefers a phrase over a paragraph number when both are given', async () => {
    const { edit } = await stage('format_text', { find: 'budget', paragraph: 3, bold: true })
    expect(edit).toMatchObject({ target: { kind: 'search', search: 'budget' } })
  })

  it('carries the search modifiers through', async () => {
    const { edit } = await stage('format_text', {
      find: 'IT',
      wholeWord: true,
      matchCase: true,
      bold: true,
    })
    expect(edit).toMatchObject({
      target: { kind: 'search', wholeWord: true, matchCase: true, firstOnly: false },
    })
  })

  // Models fill unused parameters with explicit nulls, and `Number(null)` is 0
  // — so a null paragraph would quietly retarget the edit onto paragraph 0.
  it('treats an explicit null parameter as absent, not as zero', async () => {
    const { edit } = await stage('format_text', {
      paragraph: null,
      paragraphs: null,
      from: 3,
      to: 4,
      bold: true,
    })
    expect(edit).toMatchObject({ target: { paragraphs: [3, 4] } })
  })

  it('does not mistake a targeting argument for a formatting property', async () => {
    const { out, edit } = await stage('format_text', { paragraph: 1, wholeWord: true, bold: true })
    expect(edit).toMatchObject({ formatting: { bold: true } })
    expect(out.content).not.toContain('Not applied')
  })

  // A model that sends replacement text to a formatting tool is confused, and
  // dropping the text without a word is how it stays confused.
  it('tells the model that format_text cannot change the text itself', async () => {
    const { out } = await stage('format_text', { paragraph: 1, bold: true, text: 'new wording' })
    expect(out.content).toContain('Not applied')
    expect(out.content).toContain('text')
  })

  it('describes the target in the proposal card', async () => {
    const { description } = await stage('format_text', { from: 1, to: 2, bold: true })
    expect(description).toBe('Format paragraphs 1, 2')
  })
})

describe('format_text reporting', () => {
  // Reporting success for an edit that changed nothing is what makes
  // formatting look broken to the user.
  it('refuses a call with no property to change', async () => {
    const { out } = await stage('format_text', { paragraph: 2 })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('at least one property')
  })

  it('names a property it cannot support while applying the rest', async () => {
    const { out, edit } = await stage('format_text', { paragraph: 2, bold: true, border: 'thin' })
    expect(edit).toMatchObject({ formatting: { bold: true } })
    expect(out.content).toContain('Not applied')
    expect(out.content).toContain('border')
  })

  it('fails the call outright when nothing survives validation', async () => {
    const { out } = await stage('format_text', { paragraph: 2, border: 'thin' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Nothing was changed')
  })

  it('coerces the shapes models actually emit', async () => {
    const { edit } = await stage('format_text', { paragraph: 0, fontSize: '18', bold: 'true' })
    expect(edit).toMatchObject({ formatting: { size: 18, bold: true } })
  })
})

describe('Word structure tools', () => {
  it('defaults an insertion to the end of the document', async () => {
    const { edit } = await stage('insert_paragraph', { text: 'Appendix' })
    expect(edit).toEqual({
      kind: 'insertParagraph',
      at: 'end',
      text: 'Appendix',
      style: undefined,
    })
  })

  it('accepts a paragraph number, a keyword, or a numeric string as the anchor', async () => {
    expect((await stage('insert_paragraph', { text: 'x', after: 4 })).edit).toMatchObject({ at: 4 })
    expect((await stage('insert_paragraph', { text: 'x', after: '4' })).edit).toMatchObject({
      at: 4,
    })
    expect((await stage('insert_paragraph', { text: 'x', after: 'start' })).edit).toMatchObject({
      at: 'start',
    })
  })

  it('rejects an anchor it cannot make sense of', async () => {
    const { out } = await stage('insert_paragraph', { text: 'x', after: 'somewhere nice' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Unknown position')
  })

  it('allows a blank paragraph but not a missing one', async () => {
    expect((await stage('insert_paragraph', { text: '' })).out.isError).toBe(false)
    expect((await stage('insert_paragraph', {})).out.isError).toBe(true)
  })

  it('deletes a single paragraph or a range', async () => {
    expect((await stage('delete_paragraph', { paragraph: 7 })).edit).toEqual({
      kind: 'deleteParagraphs',
      paragraphs: [7],
    })
    expect((await stage('delete_paragraph', { from: 2, to: 4 })).edit).toMatchObject({
      paragraphs: [2, 3, 4],
    })
  })

  // "bullet points 2 and 5" is a normal request that a from/to pair cannot
  // express, and a model given only a range simply declines to call the tool.
  it('lists paragraphs that are not next to each other', async () => {
    const { edit, out } = await stage('set_list', { paragraphs: [2, 4], type: 'bullet' })
    expect(out.isError).toBe(false)
    expect(edit).toMatchObject({ kind: 'setList', paragraphs: [2, 4], listType: 'bullet' })
  })

  it('refuses a list with no paragraphs to act on', async () => {
    const { out } = await stage('set_list', { type: 'bullet' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('paragraph numbers')
  })

  it('accepts the list-type synonyms models reach for', async () => {
    expect((await stage('set_list', { from: 1, to: 3, type: 'bulleted' })).edit).toMatchObject({
      listType: 'bullet',
      paragraphs: [1, 2, 3],
    })
    expect((await stage('set_list', { from: 1, to: 3, type: 'ordered' })).edit).toMatchObject({
      listType: 'number',
    })
    expect((await stage('set_list', { from: 1, to: 3, type: 'wombat' })).out.isError).toBe(true)
  })

  it('takes a table as rows of cells', async () => {
    const { edit } = await stage('insert_table', {
      rows: [
        ['Region', 'Revenue'],
        ['North', 1200],
      ],
    })
    expect(edit).toMatchObject({
      kind: 'insertTable',
      headerRow: true,
      rows: [
        ['Region', 'Revenue'],
        ['North', '1200'],
      ],
    })
  })

  // Asked for a table of data, models emit an array of objects about as often
  // as an array of arrays.
  it('turns an array of objects into a header row plus values', async () => {
    const { edit } = await stage('insert_table', {
      rows: [
        { Region: 'North', Revenue: 1200 },
        { Region: 'South', Revenue: 900 },
      ],
    })
    expect(edit).toMatchObject({
      rows: [
        ['Region', 'Revenue'],
        ['North', '1200'],
        ['South', '900'],
      ],
    })
  })

  it('rejects a table with no rows', async () => {
    expect((await stage('insert_table', { rows: [] })).out.isError).toBe(true)
  })

  it('defaults a break to a page break', async () => {
    expect((await stage('insert_break', { type: 'nonsense' })).edit).toMatchObject({
      breakType: 'page',
    })
  })

  it('links the selection by default and a phrase on request', async () => {
    expect((await stage('insert_hyperlink', { url: 'https://x.test' })).edit).toMatchObject({
      target: { kind: 'selection' },
      url: 'https://x.test',
    })
    // `text` is the link label, not a search target.
    const labelled = await stage('insert_hyperlink', {
      url: 'https://x.test',
      text: 'the policy',
      find: 'policy',
    })
    expect(labelled.edit).toMatchObject({
      target: { kind: 'search', search: 'policy' },
      text: 'the policy',
    })
  })

  it('allows an empty replacement but not a missing one', async () => {
    expect((await stage('replace_all', { find: 'x', replace: '' })).out.isError).toBe(false)
    expect((await stage('replace_all', { find: 'x' })).out.isError).toBe(true)
  })

  it('applies one margin value to all four edges', async () => {
    const { edit } = await stage('set_page_setup', { margins: 1 })
    expect(edit).toMatchObject({
      setup: { margins: { top: 1, bottom: 1, left: 1, right: 1 } },
    })
  })

  it('lets a named edge override the shared margin', async () => {
    const { edit } = await stage('set_page_setup', { margins: 1, marginTop: 2 })
    expect(edit).toMatchObject({ setup: { margins: { top: 2, left: 1 } } })
  })

  it('refuses a page setup that specifies nothing', async () => {
    expect((await stage('set_page_setup', {})).out.isError).toBe(true)
    // Null margins are "not specified", not "zero-inch margins".
    const nulls = await stage('set_page_setup', { margins: null, marginTop: null })
    expect(nulls.out.isError).toBe(true)
  })

  it('does not turn a null margin into a zero margin', async () => {
    const { edit } = await stage('set_page_setup', { orientation: 'landscape', marginTop: null })
    expect(edit).toEqual({
      kind: 'setPageSetup',
      setup: { orientation: 'landscape', pageSize: undefined },
    })
  })

  it('rejects a paper size Word does not have', async () => {
    const { out } = await stage('set_page_setup', { pageSize: 'a9' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('a4')
  })
})

describe('formatting tools in the catalog', () => {
  it('offers the full Word formatting surface', () => {
    const names = toolCatalog('word', true).map((t) => t.name)
    for (const tool of [
      'format_text',
      'insert_paragraph',
      'delete_paragraph',
      'set_list',
      'insert_table',
      'insert_break',
      'insert_hyperlink',
      'replace_all',
      'set_header_footer',
      'set_page_setup',
      'read_formatting',
    ]) {
      expect(names).toContain(tool)
    }
  })

  it('keeps the formatting tools out of Excel', () => {
    const names = toolCatalog('excel', true).map((t) => t.name)
    expect(names).not.toContain('format_text')
    expect(names).toContain('format_range')
  })

  it('withholds every new write tool when writes are not allowed', () => {
    const names = toolCatalog('word', false).map((t) => t.name)
    expect(names).not.toContain('format_text')
    expect(names).not.toContain('set_page_setup')
    // Reading formatting is not a write.
    expect(names).toContain('read_formatting')
  })

  it('still counts the retired format_paragraph as a write tool', () => {
    expect(isWriteTool('format_paragraph')).toBe(true)
    expect(isWriteTool('format_text')).toBe(true)
    expect(isWriteTool('read_formatting')).toBe(false)
  })

  // Transcripts persisted by an earlier build replay through the old name.
  it('still dispatches the retired format_paragraph', async () => {
    const { out, edit } = await stage('format_paragraph', { paragraph: 2, bold: true })
    expect(out.isError).toBe(false)
    expect(edit).toMatchObject({
      kind: 'formatText',
      target: { kind: 'paragraphs', paragraphs: [2] },
    })
  })
})

describe('read_formatting', () => {
  it('asks the adapter and returns its report', async () => {
    const { adapter } = fakeAdapter({
      readFormatting: vi.fn(async () => 'Bold: true'),
    })
    const out = await executeDocumentTool(
      'read_formatting',
      '{"paragraph":1}',
      ctx('propose', adapter).toolCtx,
    )
    expect(out.isError).toBe(false)
    expect(out.content).toBe('Bold: true')
    expect(adapter.readFormatting).toHaveBeenCalledWith({ kind: 'paragraphs', paragraphs: [1] })
  })

  // Excel's adapter has no readFormatting, so the tool has to answer rather
  // than throw on `undefined is not a function`.
  it('says so in a host that cannot read formatting', async () => {
    const { adapter } = fakeAdapter()
    expect(adapter.readFormatting).toBeUndefined()
    const out = await executeDocumentTool('read_formatting', '{}', ctx('propose', adapter).toolCtx)
    expect(out.isError).toBe(true)
  })
})

/** Run a PowerPoint tool in propose mode and hand back the edit it staged. */
async function stagePpt(tool: string, args: unknown) {
  const { adapter } = fakeAdapter({ host: 'powerpoint' })
  const c = ctx('propose', adapter)
  const out = await executeDocumentTool(tool, JSON.stringify(args), c.toolCtx)
  return { out, edit: c.proposed[0]?.edit, description: c.proposed[0]?.description }
}

describe('PowerPoint tool pack', () => {
  it('offers the PowerPoint pack, not the Word or Excel one', () => {
    const names = toolCatalog('powerpoint', true).map((t) => t.name)
    for (const tool of [
      'read_selection',
      'read_slide',
      'read_presentation',
      'read_image',
      'search_document',
      'read_formatting',
      'set_shape_text',
      'set_table_cell_text',
      'add_slide',
      'delete_slides',
      'duplicate_slide',
      'move_slide',
      'set_slide_size',
      'add_text_box',
      'add_shape',
      'add_image',
      'add_table',
      'format_slide_text',
      'delete_shape',
      'set_slide_background',
      'set_alt_text',
      'add_slide_hyperlink',
      'replace_all',
    ]) {
      expect(names).toContain(tool)
    }
    expect(names).not.toContain('replace_paragraph')
    expect(names).not.toContain('write_formula')
  })

  it('withholds PowerPoint write tools when writes are not allowed', () => {
    const names = toolCatalog('powerpoint', false).map((t) => t.name)
    expect(names).toContain('read_slide')
    expect(names).toContain('read_formatting')
    // Rendering a slide reads it, so the write ban does not reach it.
    expect(names).toContain('read_image')
    expect(names.some(isWriteTool)).toBe(false)
  })

  // Slide.getImageAsBase64 is PowerPointApi 1.8. Below that the tool is
  // withheld like a write the build cannot perform, not offered and failing.
  it('offers read_image only on a build that can render', () => {
    installPowerPointMock({ requirementVersion: '1.7' })
    expect(toolCatalog('powerpoint', true).map((t) => t.name)).not.toContain('read_image')

    for (const version of ['1.8', '1.10']) {
      installPowerPointMock({ requirementVersion: version })
      expect(toolCatalog('powerpoint', true).map((t) => t.name)).toContain('read_image')
    }

    expect(toolCatalog('word', true).map((t) => t.name)).not.toContain('read_image')
    expect(toolCatalog('excel', true).map((t) => t.name)).not.toContain('read_image')
  })

  it('read_slide reads the current slide with the deck outline', async () => {
    const { adapter } = fakeAdapter({ host: 'powerpoint' })
    const out = await executeDocumentTool('read_slide', '{}', ctx('propose', adapter).toolCtx)
    expect(out.isError).toBe(false)
    expect(out.content).toContain('context for slide')
    expect(out.content).toContain('OUTLINE')
  })

  it('read_presentation reads the whole deck', async () => {
    const { adapter } = fakeAdapter({ host: 'powerpoint' })
    const out = await executeDocumentTool(
      'read_presentation',
      '{}',
      ctx('propose', adapter).toolCtx,
    )
    expect(out.content).toContain('context for presentation')
  })

  it('stages setting one shape’s text', async () => {
    const { edit, out } = await stagePpt('set_shape_text', { slide: 2, shape: 1, text: 'New' })
    expect(out.isError).toBe(false)
    expect(edit).toEqual({ kind: 'setShapeText', slide: 2, shape: 1, text: 'New' })
  })

  it('requires both slide and shape for set_shape_text', async () => {
    expect((await stagePpt('set_shape_text', { shape: 1, text: 'x' })).out.isError).toBe(true)
    expect((await stagePpt('set_shape_text', { slide: 1, text: 'x' })).out.isError).toBe(true)
  })

  it('accepts a layout alias and omits an unnamed layout', async () => {
    const named = await stagePpt('add_slide', { layout: 'Title and Content', title: 'T' })
    expect(named.edit).toEqual({
      kind: 'addSlide',
      layout: 'titleAndContent',
      title: 'T',
      body: undefined,
    })
    const plain = await stagePpt('add_slide', {})
    expect(plain.edit).toMatchObject({ kind: 'addSlide', layout: undefined })
  })

  it('rejects a layout PowerPoint does not have', async () => {
    const { out } = await stagePpt('add_slide', { layout: 'wizardry' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Unknown layout')
  })

  it('deletes a single slide or a list', async () => {
    expect((await stagePpt('delete_slides', { slide: 3 })).edit).toEqual({
      kind: 'deleteSlides',
      slides: [3],
    })
    expect((await stagePpt('delete_slides', { slides: [1, 4] })).edit).toMatchObject({
      slides: [1, 4],
    })
    expect((await stagePpt('delete_slides', {})).out.isError).toBe(true)
  })

  it('carries geometry from inches into the edit', async () => {
    const { edit } = await stagePpt('add_text_box', {
      slide: 0,
      text: 'Note',
      left: 1,
      top: 2,
      width: 3,
      height: 0.5,
    })
    expect(edit).toMatchObject({
      kind: 'addTextBox',
      geometry: { left: 1, top: 2, width: 3, height: 0.5 },
    })
  })

  it('stages a shape with fill and line colours', async () => {
    const { edit } = await stagePpt('add_shape', {
      slide: 0,
      shapeType: 'circle',
      fillColor: 'C00000',
      lineColor: '#000000',
    })
    expect(edit).toMatchObject({
      kind: 'addShape',
      shapeType: 'ellipse',
      fillColor: '#C00000',
      lineColor: '#000000',
    })
  })

  it('rejects a shape it does not know', async () => {
    const { out } = await stagePpt('add_shape', { slide: 0, shapeType: 'dodecahedron' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Unknown shapeType')
  })

  it('takes a table as rows of cells', async () => {
    const { edit } = await stagePpt('add_table', {
      slide: 1,
      rows: [
        ['Region', 'Revenue'],
        ['North', 1200],
      ],
    })
    expect(edit).toMatchObject({
      kind: 'addTable',
      slide: 1,
      headerRow: true,
      rows: [
        ['Region', 'Revenue'],
        ['North', '1200'],
      ],
    })
  })

  it('builds a solid slide background', async () => {
    const { edit } = await stagePpt('set_slide_background', {
      slide: 2,
      type: 'solid',
      color: '#123456',
    })
    expect(edit).toEqual({
      kind: 'setSlideBackground',
      slide: 2,
      fill: { type: 'solid', color: '#123456' },
    })
  })

  it('builds a pattern slide background', async () => {
    const { edit } = await stagePpt('set_slide_background', {
      slide: 0,
      type: 'pattern',
      pattern: 'percent50',
      foregroundColor: '#000000',
      backgroundColor: '#ffffff',
    })
    expect(edit).toMatchObject({
      fill: {
        type: 'pattern',
        pattern: 'percent50',
        foregroundColor: '#000000',
        backgroundColor: '#ffffff',
      },
    })
  })

  it('rejects an unknown background type', async () => {
    const { out } = await stagePpt('set_slide_background', { slide: 0, type: 'plaid' })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Unknown background type')
  })

  it('stages formatting for a slide or shape', async () => {
    const { edit } = await stagePpt('format_slide_text', {
      slide: 1,
      shape: 2,
      bold: true,
      alignment: 'center',
      bullet: false,
      level: 1,
    })
    expect(edit).toMatchObject({
      kind: 'formatSlideText',
      target: { kind: 'shape', slide: 1, shape: 2 },
      formatting: { bold: true, alignment: 'center', bullet: false, level: 1 },
    })
  })

  it('prefers a phrase over a shape number', async () => {
    const { edit } = await stagePpt('format_slide_text', {
      slide: 1,
      shape: 2,
      find: 'budget',
      bold: true,
    })
    expect(edit).toMatchObject({ target: { kind: 'search', search: 'budget' } })
  })

  // PowerPoint's API has no paragraph spacing, and the protocol no longer
  // pretends otherwise: an undeclared property is reported as unknown while the
  // rest of the formatting still applies.
  it('names a property PowerPoint cannot set while staging the rest', async () => {
    const { out, edit } = await stagePpt('format_slide_text', {
      slide: 0,
      bold: true,
      lineSpacing: 24,
    })
    expect(edit).toMatchObject({ formatting: { bold: true } })
    expect(out.content).toContain('Not applied')
    expect(out.content).toContain('lineSpacing')
  })

  it('refuses a formatting call with nothing PowerPoint can change', async () => {
    const { out } = await stagePpt('format_slide_text', { slide: 0, lineSpacing: 24 })
    expect(out.isError).toBe(true)
    expect(out.content).toContain('Nothing was changed')
  })

  it('stages a table cell write', async () => {
    const { edit } = await stagePpt('set_table_cell_text', {
      slide: 1,
      shape: 2,
      row: 0,
      col: 3,
      text: '1,450',
    })
    expect(edit).toEqual({
      kind: 'setTableCellText',
      slide: 1,
      shape: 2,
      row: 0,
      col: 3,
      text: '1,450',
    })
  })

  it('requires whole cell indices and text', async () => {
    expect(
      (await stagePpt('set_table_cell_text', { slide: 0, shape: 1, col: 0, text: 'x' })).out,
    ).toMatchObject({ isError: true })
    expect(
      (await stagePpt('set_table_cell_text', { slide: 0, shape: 1, row: -1, col: 0, text: 'x' }))
        .out.isError,
    ).toBe(true)
    expect(
      (await stagePpt('set_table_cell_text', { slide: 0, shape: 1, row: 0, col: 0 })).out.isError,
    ).toBe(true)
  })

  it('stages a slide move with a final position', async () => {
    const { edit } = await stagePpt('move_slide', { slide: 2, to: 0 })
    expect(edit).toEqual({ kind: 'moveSlide', slide: 2, to: 0 })
    expect((await stagePpt('move_slide', { slide: 2 })).out.isError).toBe(true)
    expect((await stagePpt('move_slide', { slide: 2, to: -1 })).out.isError).toBe(true)
  })

  it('stages a slide size', async () => {
    const { edit } = await stagePpt('set_slide_size', { width: 13.333, height: 7.5 })
    expect(edit).toEqual({ kind: 'setSlideSize', width: 13.333, height: 7.5 })
    expect((await stagePpt('set_slide_size', { width: 'wide', height: 7.5 })).out.isError).toBe(
      true,
    )
  })

  it('stages alt text and a hyperlink', async () => {
    expect(
      (await stagePpt('set_alt_text', { slide: 0, shape: 1, altText: 'Chart', title: 'T' })).edit,
    ).toEqual({ kind: 'setAltText', slide: 0, shape: 1, altText: 'Chart', title: 'T' })

    expect(
      (await stagePpt('add_slide_hyperlink', { url: 'https://x.test', slide: 0, shape: 1 })).edit,
    ).toMatchObject({
      kind: 'addSlideHyperlink',
      target: { kind: 'shape', slide: 0, shape: 1 },
      url: 'https://x.test',
    })
  })

  // PowerPoint's readFormatting takes the host-neutral TextTarget; the tool
  // encodes slide/shape addressing in `paragraphs`.
  it('reports formatting for a slide and shape', async () => {
    const { adapter } = fakeAdapter({
      host: 'powerpoint',
      readFormatting: vi.fn(async () => 'report'),
    })
    const out = await executeDocumentTool(
      'read_formatting',
      '{"slide":1,"shape":2}',
      ctx('propose', adapter).toolCtx,
    )
    expect(out.content).toBe('report')
    expect(adapter.readFormatting).toHaveBeenCalledWith({
      kind: 'paragraphs',
      paragraphs: [1, 2],
    })
  })

  it('counts the new PowerPoint tools as writes', () => {
    for (const tool of [
      'set_shape_text',
      'set_table_cell_text',
      'add_slide',
      'delete_slides',
      'duplicate_slide',
      'move_slide',
      'set_slide_size',
      'add_text_box',
      'add_shape',
      'add_image',
      'add_table',
      'format_slide_text',
      'delete_shape',
      'set_slide_background',
      'set_alt_text',
      'add_slide_hyperlink',
      'replace_all',
    ]) {
      expect(isWriteTool(tool)).toBe(true)
    }
    expect(isWriteTool('read_presentation')).toBe(false)
    expect(isWriteTool('read_image')).toBe(false)
  })
})

describe('add_image', () => {
  const RESTARTED =
    'The attached image is no longer available (the host may have restarted). Capture or generate it again.'

  it('takes a slide and then base64 data or an attachment id', () => {
    const tool = toolCatalog('powerpoint', true).find((t) => t.name === 'add_image')!
    expect(tool.parameters.required).toEqual(['slide'])
    expect(tool.parameters.properties).toMatchObject({
      data: { type: 'string' },
      attachmentId: {
        type: 'string',
        description: expect.stringContaining("appears in that result's attached-image note"),
      },
    })
    expect(tool.description).toContain('attachment id')
  })

  it('stages an attached image as base64 picture data', async () => {
    const { out, edit } = await stagePpt('add_image', {
      slide: 2,
      attachmentId: ' att-chart-1 ',
      altText: 'Sales chart',
      left: 1,
      top: 1.5,
      width: 6,
    })

    expect(out.isError).toBe(false)
    expect(getAttachmentBytes).toHaveBeenCalledWith('att-chart-1')
    expect(edit).toEqual({
      kind: 'addImage',
      slide: 2,
      data: TINY_PNG_BASE64,
      mimeType: 'image/png',
      geometry: { left: 1, top: 1.5, width: 6 },
      altText: 'Sales chart',
    })
  })

  it('prefers the attached image when data is given as well', async () => {
    const { edit } = await stagePpt('add_image', {
      slide: 0,
      attachmentId: 'att-1',
      data: 'AAAA',
      mimeType: 'image/gif',
    })

    expect(edit).toMatchObject({ data: TINY_PNG_BASE64, mimeType: 'image/png' })
  })

  it('reports an attachment that is gone and stages nothing', async () => {
    vi.mocked(getAttachmentBytes).mockRejectedValueOnce({
      code: 'not_found',
      message: 'attachment not found',
    })

    const { out, edit } = await stagePpt('add_image', { slide: 0, attachmentId: 'att-gone' })

    expect(out).toEqual({ content: RESTARTED, isError: true })
    expect(edit).toBeUndefined()
  })

  it('still takes base64 data directly', async () => {
    const { out, edit } = await stagePpt('add_image', {
      slide: 1,
      data: ` ${TINY_PNG_BASE64} `,
    })

    expect(out.isError).toBe(false)
    expect(edit).toMatchObject({ kind: 'addImage', slide: 1, data: TINY_PNG_BASE64 })
    expect(getAttachmentBytes).not.toHaveBeenCalled()
  })

  it('needs data or an attachment id', async () => {
    for (const args of [{ slide: 0 }, { slide: 0, data: ' ' }, { slide: 0, attachmentId: '' }]) {
      const { out } = await stagePpt('add_image', args)
      expect(out.isError).toBe(true)
      expect(out.content).toContain('add_image requires')
    }
    expect(getAttachmentBytes).not.toHaveBeenCalled()
  })

  it('encodes a picture too large for a single step without losing bytes', async () => {
    // Well past the 32 KB step the encoder works in, so several are needed.
    const bytes = new Uint8Array(100_000)
    for (let i = 0; i < bytes.length; i++) bytes[i] = (i * 31 + (i >> 8)) & 255
    vi.mocked(getAttachmentBytes).mockResolvedValueOnce({
      buffer: bytes.buffer,
      mimeType: 'image/webp',
    })

    const { out, edit } = await stagePpt('add_image', { slide: 0, attachmentId: 'att-large' })

    expect(out.isError).toBe(false)
    expect(edit).toMatchObject({ kind: 'addImage', mimeType: 'image/webp' })
    expect(Uint8Array.from(atob((edit as { data: string }).data), (c) => c.charCodeAt(0))).toEqual(
      bytes,
    )
  })
})

describe('read_image', () => {
  /** A PowerPoint adapter whose render of a slide or shape is a real 1×1 PNG. */
  function renderAdapter() {
    return fakeAdapter({
      host: 'powerpoint',
      renderImage: vi.fn(async () => ({ data: TINY_PNG_BASE64, mimeType: 'image/png' })),
    })
  }

  it('uploads the render and returns it as an image attachment', async () => {
    const { adapter } = renderAdapter()
    const c = ctx('propose', adapter)
    const upload = vi.mocked(uploadAttachment)

    const out = await executeDocumentTool('read_image', '{"slide":3,"shape":2}', c.toolCtx)

    expect(out.isError).toBe(false)
    expect(adapter.renderImage).toHaveBeenCalledWith({ slide: 3, shape: 2 })
    expect(out.content).toBe(
      'Attached image slide-3-shape-2.png (id: att-slide-3-shape-2.png): a PNG render of shape 2 on slide 3. Look at the image to answer questions about visual content.',
    )
    expect(out.attachments).toEqual([
      {
        id: 'att-slide-3-shape-2.png',
        fileName: 'slide-3-shape-2.png',
        kind: 'image',
        mimeType: 'image/png',
        tokenEstimate: 0,
      },
    ])
    // What went up is the decoded PNG (70 bytes), named for what it shows.
    const file = upload.mock.calls[0][0]
    expect(file.name).toBe('slide-3-shape-2.png')
    expect(file.type).toBe('image/png')
    expect(file.size).toBe(70)
    // Reading is not editing: nothing is staged, even in propose mode.
    expect(c.proposed).toHaveLength(0)
  })

  it('renders the slide the user is on when no slide is named', async () => {
    const { adapter } = renderAdapter()
    const out = await executeDocumentTool('read_image', '{}', ctx('direct', adapter).toolCtx)
    expect(adapter.renderImage).toHaveBeenCalledWith({})
    expect(out.isError).toBe(false)
    expect(out.content).toContain(
      'Attached image slide-current.png (id: att-slide-current.png): a PNG render of the current',
    )
    expect(out.attachments?.[0].fileName).toBe('slide-current.png')
  })

  it('needs a slide number alongside a shape number', async () => {
    const { adapter } = renderAdapter()
    const out = await executeDocumentTool(
      'read_image',
      '{"shape":1}',
      ctx('direct', adapter).toolCtx,
    )
    expect(out.isError).toBe(true)
    expect(out.content).toContain('A shape number needs its slide')
    expect(adapter.renderImage).not.toHaveBeenCalled()
    expect(vi.mocked(uploadAttachment)).not.toHaveBeenCalled()
  })

  it('refuses numbers that are not whole and zero or greater', async () => {
    const { adapter } = renderAdapter()
    for (const args of ['{"slide":-1}', '{"slide":"first"}', '{"slide":0,"shape":1.5}']) {
      const out = await executeDocumentTool('read_image', args, ctx('direct', adapter).toolCtx)
      expect(out.isError).toBe(true)
    }
    expect(adapter.renderImage).not.toHaveBeenCalled()
  })

  // A render the model never receives is no use, so a failed upload is an
  // error, not a success with nothing attached.
  it('reports a failed upload as an error with nothing attached', async () => {
    const { adapter } = renderAdapter()
    const upload = vi.mocked(uploadAttachment)

    upload.mockRejectedValueOnce(new Error('Attachment too large'))
    const failed = await executeDocumentTool(
      'read_image',
      '{"slide":0}',
      ctx('direct', adapter).toolCtx,
    )
    expect(failed.isError).toBe(true)
    expect(failed.content).toBe('Attachment too large')
    expect(failed.attachments).toBeUndefined()

    // The API client throws plain { code, message } objects, not Errors.
    upload.mockRejectedValueOnce({ code: 'network', message: 'network error' })
    const offline = await executeDocumentTool(
      'read_image',
      '{"slide":0}',
      ctx('direct', adapter).toolCtx,
    )
    expect(offline.isError).toBe(true)
    expect(offline.content).toBe('network error')
  })

  it('reports a failed render as an error', async () => {
    const { adapter } = fakeAdapter({
      host: 'powerpoint',
      renderImage: vi.fn(async () => {
        throw new Error('Rendering a slide needs PowerPointApi 1.8 or newer.')
      }),
    })
    const out = await executeDocumentTool('read_image', '{}', ctx('direct', adapter).toolCtx)
    expect(out.isError).toBe(true)
    expect(out.content).toBe('Rendering a slide needs PowerPointApi 1.8 or newer.')
    expect(vi.mocked(uploadAttachment)).not.toHaveBeenCalled()
  })

  it('says so outside PowerPoint', async () => {
    const word = fakeAdapter({ renderImage: vi.fn() })
    const wordOut = await executeDocumentTool(
      'read_image',
      '{}',
      ctx('direct', word.adapter).toolCtx,
    )
    expect(wordOut).toEqual({
      content: 'read_image is only available in PowerPoint.',
      isError: true,
    })
    expect(word.adapter.renderImage).not.toHaveBeenCalled()

    // A PowerPoint adapter too old to render answers the same way.
    const bare = fakeAdapter({ host: 'powerpoint' })
    expect(bare.adapter.renderImage).toBeUndefined()
    const bareOut = await executeDocumentTool(
      'read_image',
      '{}',
      ctx('direct', bare.adapter).toolCtx,
    )
    expect(bareOut).toEqual(wordOut)
  })
})
