// The review card summarises every staged edit by kind. PowerPoint added
// thirteen kinds at once, then three more (move, size, table cell), and an
// unhandled one renders as an empty preview — the user is asked to approve a
// change they cannot see. This walks all of them through `previewOf` via the
// rendered card.

import { describe, it, expect, beforeEach } from 'vitest'
import { render } from '@testing-library/react'
import type { Edit } from '@openofficellm/shared'
import { ProposedEdits } from '../ProposedEdits'
import { useProposalStore, type Proposal } from '../../store/proposalStore'
import { useChatStore } from '../../store/chatStore'
import { installFakeShell } from '../../test/fakeShell'

installFakeShell({ host: 'powerpoint', adapter: null })

const CASES: { edit: Edit; expect: string }[] = [
  {
    edit: { kind: 'setShapeText', slide: 0, shape: 1, text: 'Hello' },
    expect: 'Slide 1, shape 2: Hello',
  },
  {
    edit: { kind: 'setTableCellText', slide: 2, shape: 1, row: 1, col: 0, text: '1450' },
    expect: 'Slide 3, shape 2, cell 2,1: 1450',
  },
  {
    edit: { kind: 'addSlide', layout: 'titleAndContent', title: 'Intro', body: 'Agenda' },
    expect: 'Intro',
  },
  { edit: { kind: 'deleteSlides', slides: [1, 2] }, expect: 'Delete slides 2, 3' },
  { edit: { kind: 'duplicateSlide', slide: 0 }, expect: 'Duplicate slide 1' },
  { edit: { kind: 'moveSlide', slide: 2, to: 0 }, expect: 'Move slide 3 to position 1' },
  {
    edit: { kind: 'setSlideSize', width: 13.33, height: 7.5 },
    expect: 'Slide size: 13.33 × 7.5 in',
  },
  { edit: { kind: 'addTextBox', slide: 2, text: 'Note' }, expect: 'Text box on slide 3: Note' },
  {
    edit: { kind: 'addShape', slide: 0, shapeType: 'roundedRectangle', text: 'Yes' },
    expect: 'rounded rectangle on slide 1: Yes',
  },
  {
    edit: { kind: 'addImage', slide: 3, data: 'abc', altText: 'Chart' },
    expect: 'Image on slide 4: Chart',
  },
  {
    edit: {
      kind: 'addTable',
      slide: 0,
      rows: [
        ['A', 'B'],
        ['1', '2'],
      ],
    },
    expect: 'A | B',
  },
  {
    edit: {
      kind: 'formatSlideText',
      target: { kind: 'slide', slide: 1 },
      formatting: { bold: true, size: 18 },
    },
    expect: 'slide 2: bold: true, size: 18',
  },
  { edit: { kind: 'deleteShape', slide: 0, shape: 2 }, expect: 'Delete shape 3 on slide 1' },
  {
    edit: { kind: 'setSlideBackground', slide: 0, fill: { type: 'solid', color: '#ffffff' } },
    expect: 'Slide 1 background: solid #ffffff',
  },
  {
    edit: { kind: 'setAltText', slide: 0, shape: 1, altText: 'Logo' },
    expect: 'Alt text for shape 2 on slide 1: Logo',
  },
  {
    edit: {
      kind: 'addSlideHyperlink',
      target: { kind: 'shape', slide: 1, shape: 0 },
      url: 'https://example.com',
      text: 'Site',
    },
    expect: 'Site → https://example.com (shape 1 on slide 2)',
  },
]

function stage(edit: Edit, i: number): Proposal {
  return { id: `p${i}`, description: `Change ${i + 1}`, edit, turnId: 't1' }
}

beforeEach(() => {
  useProposalStore.setState({ proposals: [], applying: false, lastResult: null })
  useChatStore.setState({ runSnapshot: null, streaming: false })
})

describe('ProposedEdits previews for PowerPoint', () => {
  it('renders a non-empty, kind-specific preview for every PowerPoint edit kind', () => {
    useProposalStore.setState({ proposals: CASES.map((c, i) => stage(c.edit, i)) })
    const { container } = render(<ProposedEdits />)

    const previews = Array.from(container.querySelectorAll('pre'))
    expect(previews).toHaveLength(CASES.length)
    CASES.forEach((c, i) => {
      const text = previews[i].textContent ?? ''
      expect(text.length).toBeGreaterThan(0)
      expect(text).toContain(c.expect)
    })
  })

  it('shows one-based slide numbers and leaves unset formatting fields out', () => {
    useProposalStore.setState({
      proposals: [
        stage(
          {
            kind: 'formatSlideText',
            target: { kind: 'shape', slide: 4, shape: 0 },
            formatting: { italic: true },
          },
          0,
        ),
      ],
    })
    const { container } = render(<ProposedEdits />)
    const text = container.querySelector('pre')?.textContent ?? ''
    expect(text).toContain('shape 1 on slide 5')
    expect(text).toContain('italic: true')
    expect(text).not.toContain('undefined')
  })
})
