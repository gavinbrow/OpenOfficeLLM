import { describe, it, expect, afterEach } from 'vitest'
import { PowerPointAdapter } from '../powerpoint'
import { toolCatalog, isWriteTool } from '../tools'
import { installPowerPointMock, uninstallOfficeMocks, TINY_PNG_BASE64 } from './mockOffice'

afterEach(() => uninstallOfficeMocks())

function deck() {
  return [
    { title: 'Quarterly Review', shapes: [{ text: 'Revenue rose 11%' }] },
    { title: 'Risks', shapes: [{ text: 'Freight contracts renew in January' }] },
  ]
}

describe('PowerPointAdapter.getContext', () => {
  it('returns the selected text when there is one', async () => {
    installPowerPointMock({ slides: deck(), selectionText: 'Freight contracts renew' })
    const ctx = await new PowerPointAdapter().getContext('selection')
    expect(ctx.host).toBe('powerpoint')
    expect(ctx.scope).toBe('selection')
    expect(ctx.text).toBe('Freight contracts renew')
  })

  // Nothing highlighted is the common case: the user clicked into the pane. The
  // answer is the slide they are looking at, not an empty string.
  it('falls back to the current slide when nothing is selected', async () => {
    installPowerPointMock({ slides: deck(), selectionSlide: 1 })
    const ctx = await new PowerPointAdapter().getContext('selection')
    expect(ctx.scope).toBe('slide')
    expect(ctx.text).toContain('Risks')
    expect(ctx.text).toContain('Freight contracts renew in January')
  })

  it('reads the current slide with numbered shapes', async () => {
    installPowerPointMock({ slides: deck() })
    const ctx = await new PowerPointAdapter().getContext('slide')
    expect(ctx.text).toContain('Slide 0: Quarterly Review')
    expect(ctx.text).toContain('[shape 0] Title 1')
    expect(ctx.text).toContain('[shape 1] Content')
    expect(ctx.outline).toContain('[slide 1] Risks')
  })

  // office-js#6906: a table shape throws on textFrame, so its text has to come
  // through the table object or the read loses the whole table.
  it('reads table contents rather than skipping the shape', async () => {
    installPowerPointMock({
      slides: [
        {
          title: 'Data',
          shapes: [
            {
              table: [
                ['Region', 'Revenue'],
                ['North', '1200'],
              ],
            },
          ],
        },
      ],
    })
    const ctx = await new PowerPointAdapter().getContext('slide')
    expect(ctx.text).toContain('table 2×2')
    expect(ctx.text).toContain('| Region | Revenue |')
    expect(ctx.text).toContain('| North | 1200 |')
  })

  // A picture carries no text, so it used to vanish from the read. The model
  // still needs to know it is there, and its number, to render it.
  it('lists pictures and charts by number and leaves text shapes as they were', async () => {
    installPowerPointMock({
      slides: [
        {
          title: 'Data',
          shapes: [
            { type: 'Image', name: 'Logo' },
            { type: 'Chart', name: '' },
            { text: 'Revenue rose 11%' },
            { type: 'Line', name: 'Connector' },
          ],
        },
      ],
    })
    const ctx = await new PowerPointAdapter().getContext('slide')
    expect(ctx.text).toContain('[shape 1] Logo (picture)')
    expect(ctx.text).toContain('[shape 2] chart (chart)')
    expect(ctx.text).toContain('[shape 3] Content:\n    Revenue rose 11%')
    // A line has nothing to look at, so it is still left out.
    expect(ctx.text).not.toContain('Connector')
  })

  it('lists a picture on a build without the 1.10 text-frame probe', async () => {
    installPowerPointMock({
      slides: [{ title: 'Data', shapes: [{ type: 'Image', name: 'Logo' }] }],
      requirementVersion: '1.4',
    })
    const ctx = await new PowerPointAdapter().getContext('slide')
    expect(ctx.text).toContain('[shape 1] Logo (picture)')
  })

  it('numbers the slides of the whole deck and builds the outline from titles', async () => {
    installPowerPointMock({ slides: deck() })
    const ctx = await new PowerPointAdapter().getContext('presentation')
    expect(ctx.scope).toBe('presentation')
    expect(ctx.text).toContain('Slide 0: Quarterly Review')
    expect(ctx.text).toContain('Slide 1: Risks')
    expect(ctx.outline).toBe('- [slide 0] Quarterly Review\n- [slide 1] Risks')
  })

  it('truncates a deck that is too large to send', async () => {
    installPowerPointMock({
      slides: [{ title: 'Long', shapes: [{ text: 'x'.repeat(61_000) }] }],
    })
    const ctx = await new PowerPointAdapter().getContext('presentation')
    expect(ctx.text).toContain('deck truncated')
    expect(ctx.text.length).toBeLessThan(61_000)
  })

  it('reports an empty deck without throwing', async () => {
    installPowerPointMock({ slides: [] })
    const ctx = await new PowerPointAdapter().getContext('presentation')
    expect(ctx.text).toBe('')
  })

  it('returns nothing for scope none', async () => {
    installPowerPointMock({ slides: deck() })
    const ctx = await new PowerPointAdapter().getContext('none')
    expect(ctx.text).toBe('')
    expect(ctx.tokenEstimate).toBe(0)
  })
})

describe('PowerPointAdapter.applyEdits', () => {
  it('sets shape text in place', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setShapeText', slide: 1, shape: 1, text: 'Freight renews in March' },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides[1].shapes[1].text).toBe('Freight renews in March')
  })

  it('rejects a slide or shape that does not exist', async () => {
    installPowerPointMock({ slides: deck() })
    const adapter = new PowerPointAdapter()
    const slide = await adapter.applyEdits([
      { kind: 'setShapeText', slide: 9, shape: 0, text: 'x' },
    ])
    expect(slide.ok).toBe(false)
    expect(slide.summary).toContain('does not exist')
    const shape = await adapter.applyEdits([
      { kind: 'setShapeText', slide: 0, shape: 9, text: 'x' },
    ])
    expect(shape.ok).toBe(false)
    expect(shape.summary).toContain('Shape 9')
  })

  it('refuses to write a table through its text frame', async () => {
    installPowerPointMock({
      slides: [{ title: 'Data', shapes: [{ table: [['a', 'b']] }] }],
    })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setShapeText', slide: 0, shape: 1, text: 'nope' },
    ])
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('is a table')
  })

  // PowerPoint flushes queued commands when the run resolves, so validating
  // while applying would commit the earlier edits of a rejected batch.
  it('applies nothing when any edit in the batch is rejected', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setShapeText', slide: 0, shape: 1, text: 'changed' },
      { kind: 'setShapeText', slide: 99, shape: 0, text: 'nope' },
    ])
    expect(result.ok).toBe(false)
    expect(state.slides[0].shapes[1].text).toBe('Revenue rose 11%')
  })

  it('appends a slide with a layout and fills its placeholders', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addSlide',
        layout: 'titleAndContent',
        title: 'Next steps',
        body: 'Ship the deck',
      },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides).toHaveLength(3)
    expect(state.slides[2].shapes[0].text).toBe('Next steps')
    expect(state.slides[2].shapes[1].text).toBe('Ship the deck')
  })

  it('appends a slide with the deck default layout when none is named', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([{ kind: 'addSlide', title: 'Next' }])
    expect(result.ok).toBe(true)
    expect(state.slides).toHaveLength(3)
    expect(state.slides[2].shapes[0].text).toBe('Next')
  })

  it('deletes slides without the indices sliding underneath the batch', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'deleteSlides', slides: [0, 1] },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides).toHaveLength(0)
  })

  it('duplicates a slide directly after the source', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([{ kind: 'duplicateSlide', slide: 0 }])
    expect(result.ok).toBe(true)
    expect(state.exportedSlides).toBe(1)
    expect(state.insertedBase64).toHaveLength(1)
    expect(state.slides).toHaveLength(3)
    expect(state.slides[1].shapes[0].text).toBe('Quarterly Review')
  })

  it('adds a text box, converting inches to points', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addTextBox',
        slide: 0,
        text: 'Note',
        geometry: { left: 1, top: 2, width: 3, height: 0.5 },
      },
    ])
    expect(result.ok).toBe(true)
    const added = state.slides[0].shapes[state.slides[0].shapes.length - 1]
    expect(added).toMatchObject({ type: 'TextBox', text: 'Note', left: 72, top: 144, width: 216 })
    expect(added.height).toBe(36)
  })

  it('adds a shape with fill, line, and text', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addShape',
        slide: 0,
        shapeType: 'roundedRectangle',
        text: 'Callout',
        fillColor: '#C00000',
        lineColor: '#000000',
        lineWidth: 2,
      },
    ])
    expect(result.ok).toBe(true)
    const added = state.slides[0].shapes[state.slides[0].shapes.length - 1]
    expect(added.text).toBe('Callout')
    expect(added.fill?.solid).toBe('#C00000')
    expect(added.line).toMatchObject({ color: '#000000', weight: 2, visible: true })
  })

  it('adds a line through addLine rather than a geometric shape', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'addShape', slide: 0, shapeType: 'line' },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides[0].shapes[state.slides[0].shapes.length - 1].type).toBe('Line')
  })

  it('adds an image as a picture-filled shape and sets alt text', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addImage',
        slide: 0,
        data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
        altText: 'A one-pixel test image',
      },
    ])
    expect(result.ok).toBe(true)
    const added = state.slides[0].shapes[state.slides[0].shapes.length - 1]
    expect(added.fill?.image).toBeTruthy()
    expect(added.altTextDescription).toBe('A one-pixel test image')
  })

  it('rejects image data that is not base64', async () => {
    installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'addImage', slide: 0, data: 'not an image!' },
    ])
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('base64')
  })

  it('adds a table with a highlighted header row', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addTable',
        slide: 0,
        rows: [['Region', 'Revenue'], ['North']],
        headerRow: true,
      },
    ])
    expect(result.ok).toBe(true)
    const added = state.slides[0].shapes[state.slides[0].shapes.length - 1]
    expect(added.table?.values).toEqual([
      ['Region', 'Revenue'],
      ['North', ''],
    ])
    expect(state.tableStyles).toEqual([{ firstRowHighlighted: true }])
  })

  it('formats one shape', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'formatSlideText',
        target: { kind: 'shape', slide: 0, shape: 1 },
        formatting: {
          bold: true,
          size: 18,
          color: '#C00000',
          alignment: 'center',
          bullet: true,
          level: 2,
        },
      },
    ])
    expect(result.ok).toBe(true)
    const shape = state.slides[0].shapes[1]
    expect(shape.font).toMatchObject({ bold: true, size: 18, color: '#C00000' })
    expect(shape.alignment).toBe('Center')
    expect(shape.bullet).toBe(true)
    expect(shape.level).toBe(2)
  })

  it('formats every occurrence of a phrase through substrings', async () => {
    const state = installPowerPointMock({
      slides: [{ title: 'Spending', shapes: [{ text: 'The budget is fixed. The budget holds.' }] }],
    })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'formatSlideText',
        target: { kind: 'search', search: 'budget' },
        formatting: { italic: true },
      },
    ])
    expect(result.ok).toBe(true)
    expect(result.summary).toContain('2 occurrences')
    const hits = state.ranges.filter((r) => r.text === 'budget')
    expect(hits).toHaveLength(2)
    expect(hits.every((h) => h.font.italic === true)).toBe(true)
    // The whole frame was not blanket-italicised.
    expect(state.slides[0].shapes[1].font.italic).toBeUndefined()
  })

  it('rejects a non-table shape and an out-of-range cell', async () => {
    installPowerPointMock({
      slides: [{ title: 'Data', shapes: [{ table: [['a', 'b']] }] }],
    })
    const adapter = new PowerPointAdapter()

    // Shape 0 is the title placeholder, not a table.
    const notTable = await adapter.applyEdits([
      { kind: 'setTableCellText', slide: 0, shape: 0, row: 0, col: 0, text: 'x' },
    ])
    expect(notTable.ok).toBe(false)
    expect(notTable.summary).toContain('is not a table')

    const badRow = await adapter.applyEdits([
      { kind: 'setTableCellText', slide: 0, shape: 1, row: 5, col: 0, text: 'x' },
    ])
    expect(badRow.ok).toBe(false)
    expect(badRow.summary).toContain('Row 5 does not exist')

    const badCol = await adapter.applyEdits([
      { kind: 'setTableCellText', slide: 0, shape: 1, row: 0, col: 9, text: 'x' },
    ])
    expect(badCol.ok).toBe(false)
    expect(badCol.summary).toContain('Column 9 does not exist')
  })

  it('writes one table cell without touching its neighbours', async () => {
    const state = installPowerPointMock({
      slides: [{ title: 'Data', shapes: [{ table: [['North', '1200']] }] }],
    })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setTableCellText', slide: 0, shape: 1, row: 0, col: 1, text: '1450' },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides[0].shapes[1].table?.values).toEqual([['North', '1450']])
  })

  it('moves a slide to its final position', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'moveSlide', slide: 0, to: 1 },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides.map((s) => s.shapes[0].text)).toEqual(['Risks', 'Quarterly Review'])
    expect(state.moves).toEqual([{ id: 'slide-1', to: 1 }])
  })

  it('rejects an out-of-range move and changes nothing', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const adapter = new PowerPointAdapter()
    const from = await adapter.applyEdits([{ kind: 'moveSlide', slide: 9, to: 0 }])
    expect(from.ok).toBe(false)
    expect(from.summary).toContain('does not exist')

    const to = await adapter.applyEdits([{ kind: 'moveSlide', slide: 0, to: 9 }])
    expect(to.ok).toBe(false)
    expect(to.summary).toContain('Position 9 does not exist')
    expect(state.slides.map((s) => s.shapes[0].text)).toEqual(['Quarterly Review', 'Risks'])
  })

  it('sets the slide size, converting inches to points', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setSlideSize', width: 13.333, height: 7.5 },
    ])
    expect(result.ok).toBe(true)
    expect(state.pageSize.width).toBeCloseTo(959.98, 1)
    expect(state.pageSize.height).toBe(540)
  })

  it('refuses a slide size outside sane bounds', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const adapter = new PowerPointAdapter()
    for (const size of [
      { width: 0.5, height: 7.5 },
      { width: 13.333, height: 60 },
    ]) {
      const result = await adapter.applyEdits([{ kind: 'setSlideSize', ...size }])
      expect(result.ok).toBe(false)
      expect(result.summary).toContain('between 1 and 56 inches')
    }
    expect(state.pageSize).toEqual({ width: 960, height: 540 })
  })

  it('formats table cell text', async () => {
    const state = installPowerPointMock({
      slides: [{ title: 'Data', shapes: [{ table: [['North', '1200']] }] }],
    })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'formatSlideText',
        target: { kind: 'shape', slide: 0, shape: 1 },
        formatting: { bold: true, alignment: 'right' },
      },
    ])
    expect(result.ok).toBe(true)
    const table = state.slides[0].shapes[1]
    expect(table.cellFonts?.['0,0']).toMatchObject({ bold: true })
    expect(table.cellAlignment?.['0,0']).toBe('Right')
  })

  it('deletes a shape', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'deleteShape', slide: 0, shape: 1 },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides[0].shapes).toHaveLength(1)
  })

  it('sets a solid slide background', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setSlideBackground', slide: 1, fill: { type: 'solid', color: '#123456' } },
    ])
    expect(result.ok).toBe(true)
    expect(state.backgrounds).toEqual([{ slide: 1, type: 'solid', color: '#123456' }])
  })

  it('sets alt text and title', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setAltText', slide: 0, shape: 1, altText: 'Revenue chart', title: 'Chart' },
    ])
    expect(result.ok).toBe(true)
    expect(state.slides[0].shapes[1]).toMatchObject({
      altTextDescription: 'Revenue chart',
      altTextTitle: 'Chart',
    })
  })

  it('links a phrase', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addSlideHyperlink',
        target: { kind: 'search', search: 'handbook' },
        url: 'https://example.com',
      },
    ])
    // No "handbook" in this deck: a miss must be an error, not a silent success.
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('No text matching')

    const linked = await new PowerPointAdapter().applyEdits([
      {
        kind: 'addSlideHyperlink',
        target: { kind: 'search', search: 'Freight' },
        url: 'https://example.com',
      },
    ])
    expect(linked.ok).toBe(true)
    expect(state.hyperlinks[0]).toMatchObject({ text: 'Freight', url: 'https://example.com' })
  })

  it('replaces text across slides and table cells', async () => {
    const state = installPowerPointMock({
      slides: [
        { title: 'Results', shapes: [{ text: 'FY24 was strong.' }] },
        { title: 'Data', shapes: [{ table: [['FY24', 'FY25']] }] },
      ],
    })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'replaceAll', find: 'FY24', replace: 'FY2024' },
    ])
    expect(result.ok).toBe(true)
    expect(result.summary).toContain('2 occurrences')
    expect(state.slides[0].shapes[1].text).toBe('FY2024 was strong.')
    expect(state.slides[1].shapes[1].table?.values[0][0]).toBe('FY2024')
  })

  it('says so when there is nothing to replace', async () => {
    installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'replaceAll', find: 'ebitda', replace: 'x' },
    ])
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('No occurrences')
  })

  it('rejects a Word or Excel edit kind', async () => {
    installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'setCellValues', sheet: 'Sheet1', cells: [{ cell: 'A1', value: 1 }] },
    ])
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('not supported in PowerPoint')
  })

  it('is a no-op for an empty edit list', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([])
    expect(result.ok).toBe(true)
    expect(state.slides).toHaveLength(2)
  })
})

describe('PowerPointAdapter capability gating', () => {
  it('refuses background, alt text, hyperlinks and duplication on an old build', async () => {
    const state = installPowerPointMock({ slides: deck(), requirementVersion: '1.4' })
    const adapter = new PowerPointAdapter()

    const background = await adapter.applyEdits([
      { kind: 'setSlideBackground', slide: 0, fill: { type: 'solid', color: '#ffffff' } },
    ])
    expect(background.ok).toBe(false)
    expect(background.summary).toContain('needs PowerPointApi 1.10')

    const alt = await adapter.applyEdits([{ kind: 'setAltText', slide: 0, shape: 0, altText: 'x' }])
    expect(alt.ok).toBe(false)

    const link = await adapter.applyEdits([
      {
        kind: 'addSlideHyperlink',
        target: { kind: 'shape', slide: 0, shape: 1 },
        url: 'https://x.test',
      },
    ])
    expect(link.ok).toBe(false)

    const duplicate = await adapter.applyEdits([{ kind: 'duplicateSlide', slide: 0 }])
    expect(duplicate.ok).toBe(false)

    // The basics still work on a 1.4 build.
    const text = await adapter.applyEdits([
      { kind: 'setShapeText', slide: 0, shape: 1, text: 'still editable' },
    ])
    expect(text.ok).toBe(true)
    expect(state.slides[0].shapes[1].text).toBe('still editable')
  })

  it('refuses 1.8 font attributes on a 1.4 build', async () => {
    installPowerPointMock({ slides: deck(), requirementVersion: '1.6' })
    const result = await new PowerPointAdapter().applyEdits([
      {
        kind: 'formatSlideText',
        target: { kind: 'shape', slide: 0, shape: 1 },
        formatting: { strikeThrough: true },
      },
    ])
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('PowerPointApi 1.8')
  })

  it('refuses move, slide size and table-cell edits on builds that lack them', async () => {
    const state = installPowerPointMock({ slides: deck(), requirementVersion: '1.6' })
    const adapter = new PowerPointAdapter()

    const move = await adapter.applyEdits([{ kind: 'moveSlide', slide: 0, to: 1 }])
    expect(move.ok).toBe(false)
    expect(move.summary).toContain('PowerPointApi 1.8')

    const size = await adapter.applyEdits([{ kind: 'setSlideSize', width: 13.333, height: 7.5 }])
    expect(size.ok).toBe(false)
    expect(size.summary).toContain('PowerPointApi 1.10')

    await installPowerPointMock({
      slides: [{ title: 'Data', shapes: [{ table: [['a']] }] }],
      requirementVersion: '1.6',
    })
    const cell = await adapter.applyEdits([
      { kind: 'setTableCellText', slide: 0, shape: 1, row: 0, col: 0, text: 'x' },
    ])
    expect(cell.ok).toBe(false)
    expect(cell.summary).toContain('PowerPointApi 1.8')
    expect(state.pageSize).toEqual({ width: 960, height: 540 })
  })

  it('advertises only the tools the build can run', () => {
    installPowerPointMock({ slides: deck(), requirementVersion: '1.4' })
    const old = toolCatalog('powerpoint', true).map((t) => t.name)
    expect(old).toContain('set_shape_text')
    expect(old).toContain('add_slide')
    expect(old).toContain('delete_slides')
    expect(old).toContain('format_slide_text')
    expect(old).toContain('replace_all')
    expect(old).not.toContain('duplicate_slide')
    expect(old).not.toContain('set_slide_background')
    expect(old).not.toContain('set_alt_text')
    expect(old).not.toContain('add_slide_hyperlink')
    expect(old).not.toContain('add_image')
    expect(old).not.toContain('add_table')
    expect(old).not.toContain('move_slide')
    expect(old).not.toContain('set_slide_size')
    expect(old).not.toContain('set_table_cell_text')
    expect(old).not.toContain('read_image')
    expect(isWriteTool('set_shape_text')).toBe(true)
    expect(isWriteTool('move_slide')).toBe(true)
    expect(isWriteTool('read_slide')).toBe(false)
    expect(isWriteTool('read_image')).toBe(false)

    installPowerPointMock({ slides: deck(), requirementVersion: '1.10' })
    const modern = toolCatalog('powerpoint', true).map((t) => t.name)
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
      expect(modern).toContain(tool)
    }
  })
})

describe('PowerPointAdapter truncation limits', () => {
  it('refuses a search longer than PowerPoint’s find box accepts', async () => {
    installPowerPointMock({ slides: deck() })
    const result = await new PowerPointAdapter().applyEdits([
      { kind: 'replaceAll', find: 'x'.repeat(300), replace: 'y' },
    ])
    expect(result.ok).toBe(false)
    expect(result.summary).toContain('too long')
  })
})

describe('PowerPointAdapter.search', () => {
  it('returns slide and shape locations usable in edits', async () => {
    installPowerPointMock({ slides: deck() })
    const hits = await new PowerPointAdapter().search('freight')
    expect(hits).toHaveLength(1)
    expect(hits[0].location).toBe('slide 1, shape 1')
  })

  it('locates table cell matches', async () => {
    installPowerPointMock({
      slides: [
        {
          title: 'Data',
          shapes: [
            {
              table: [
                ['Region', 'Revenue'],
                ['North', '1200'],
              ],
            },
          ],
        },
      ],
    })
    const hits = await new PowerPointAdapter().search('north')
    expect(hits[0].location).toBe('slide 0, shape 1 (cell 2,1)')
  })

  it('matches case-insensitively and returns nothing for a miss', async () => {
    installPowerPointMock({ slides: deck() })
    expect(await new PowerPointAdapter().search('REVENUE')).toHaveLength(1)
    expect(await new PowerPointAdapter().search('zzz')).toHaveLength(0)
  })
})

describe('PowerPointAdapter.readFormatting', () => {
  it('reports the font and paragraph formatting of a shape', async () => {
    const state = installPowerPointMock({ slides: deck() })
    state.slides[1].shapes[1].font.bold = true
    state.slides[1].shapes[1].font.size = 18
    const report = await new PowerPointAdapter().readFormatting({
      kind: 'paragraphs',
      paragraphs: [1, 1],
    })
    expect(report).toContain('slide 1, shape 1')
    expect(report).toContain('Bold: true')
    expect(report).toContain('18pt')
  })

  it('reports a slide with no text', async () => {
    installPowerPointMock({ slides: [{}] })
    const report = await new PowerPointAdapter().readFormatting({
      kind: 'paragraphs',
      paragraphs: [0],
    })
    expect(report).toContain('no text')
  })
})

describe('PowerPointAdapter.renderImage', () => {
  it('renders the slide the user is on when no slide is named', async () => {
    const state = installPowerPointMock({ slides: deck(), selectionSlide: 1 })
    const image = await new PowerPointAdapter().renderImage({})
    expect(image.mimeType).toBe('image/png')
    expect(image.data).toBe(TINY_PNG_BASE64)
    expect(state.imageRenders).toEqual([{ slide: 1, width: 1280 }])
  })

  it('renders a named slide at 1280 pixels wide', async () => {
    const state = installPowerPointMock({ slides: deck(), selectionSlide: 1 })
    await new PowerPointAdapter().renderImage({ slide: 0 })
    expect(state.imageRenders).toEqual([{ slide: 0, width: 1280 }])
  })

  it('renders one shape of a slide', async () => {
    const state = installPowerPointMock({ slides: deck() })
    await new PowerPointAdapter().renderImage({ slide: 1, shape: 1 })
    expect(state.imageRenders).toEqual([{ slide: 1, shape: 1, width: 1280 }])
  })

  // Slide.getImageAsBase64 is 1.8 and the shape equivalent is 1.10, so a build
  // in between can render the slide but not a shape on it.
  it('refuses a render the build has no API for', async () => {
    const state = installPowerPointMock({ slides: deck(), requirementVersion: '1.7' })
    await expect(new PowerPointAdapter().renderImage({})).rejects.toThrow('PowerPointApi 1.8')
    expect(state.imageRenders).toHaveLength(0)

    for (const version of ['1.8', '1.9']) {
      const between = installPowerPointMock({ slides: deck(), requirementVersion: version })
      await expect(new PowerPointAdapter().renderImage({ slide: 0, shape: 1 })).rejects.toThrow(
        'PowerPointApi 1.10',
      )
      expect(between.imageRenders).toHaveLength(0)
      await new PowerPointAdapter().renderImage({ slide: 0 })
      expect(between.imageRenders).toEqual([{ slide: 0, width: 1280 }])
    }
  })

  it('refuses a slide or shape that does not exist', async () => {
    installPowerPointMock({ slides: deck() })
    const adapter = new PowerPointAdapter()
    await expect(adapter.renderImage({ slide: 9 })).rejects.toThrow('Slide 9 does not exist')
    await expect(adapter.renderImage({ slide: -1 })).rejects.toThrow(
      'Rendering needs a slide number',
    )
    await expect(adapter.renderImage({ slide: 0, shape: 9 })).rejects.toThrow(
      'Shape 9 does not exist',
    )
    await expect(adapter.renderImage({ slide: 0, shape: -1 })).rejects.toThrow(
      'Rendering needs a shape number',
    )
  })

  it('refuses to render an empty deck', async () => {
    installPowerPointMock({ slides: [] })
    await expect(new PowerPointAdapter().renderImage({})).rejects.toThrow(
      'The presentation has no slides.',
    )
  })
})

describe('PowerPointAdapter snapshot/restore', () => {
  it('round-trips text, geometry, and removes shapes and slides the run added', async () => {
    const state = installPowerPointMock({ slides: deck() })
    const adapter = new PowerPointAdapter()
    const snap = await adapter.snapshot()

    state.slides[0].shapes[1].text = 'changed'
    state.slides[0].shapes[1].left = 999
    state.slides[0].shapes.push({
      id: 'run-added',
      name: 'Added',
      type: 'TextBox',
      text: 'run output',
      left: 10,
      top: 10,
      width: 10,
      height: 10,
      font: {},
    })
    state.slides.push({ id: 'run-added-slide', shapes: [] })

    await adapter.restore(snap)
    expect(state.slides).toHaveLength(2)
    expect(state.slides[0].shapes).toHaveLength(2)
    expect(state.slides[0].shapes[1].text).toBe('Revenue rose 11%')
    expect(state.slides[0].shapes[1].left).toBe(72)
  })

  it('keeps the right slides when a duplicate is reverted', async () => {
    const state = installPowerPointMock({
      slides: [{ title: 'A' }, { title: 'B' }],
    })
    const adapter = new PowerPointAdapter()
    const snap = await adapter.snapshot()
    await adapter.applyEdits([{ kind: 'duplicateSlide', slide: 0 }])
    expect(state.slides.map((s) => s.shapes[0].text)).toEqual(['A', 'A', 'B'])
    await adapter.restore(snap)
    // The copy is removed by id; the original B is not mistaken for it.
    expect(state.slides.map((s) => s.shapes[0].text)).toEqual(['A', 'B'])
  })

  it('restores the slide order when a run reordered the deck', async () => {
    const state = installPowerPointMock({
      slides: [{ title: 'A' }, { title: 'B' }, { title: 'C' }],
    })
    const adapter = new PowerPointAdapter()
    const snap = await adapter.snapshot()

    await adapter.applyEdits([{ kind: 'moveSlide', slide: 2, to: 0 }])
    expect(state.slides.map((s) => s.shapes[0].text)).toEqual(['C', 'A', 'B'])

    await adapter.restore(snap)
    expect(state.slides.map((s) => s.shapes[0].text)).toEqual(['A', 'B', 'C'])
  })

  it('refuses a snapshot it cannot understand', async () => {
    installPowerPointMock({ slides: deck() })
    await expect(
      new PowerPointAdapter().restore({
        id: 'snap',
        host: 'powerpoint',
        createdAt: new Date().toISOString(),
        sizeBytes: 1,
        data: { kind: 'workbook' },
      }),
    ).rejects.toThrow(/cannot be restored/)
  })
})
