// PowerPoint prompt wiring: how the host names the app, describes the two
// deck scopes, and states the API-imposed limits. The limits matter as much as
// the capabilities — a model promised speaker notes or animations will produce
// a run that cannot finish — while reordering and slide size are real APIs and
// have to be described as supported.

import { describe, it, expect, vi } from 'vitest'
import type { ChatRequest, DocumentContext } from '@openofficellm/shared'

vi.mock('../attachments/index.js', () => ({
  getMeta: vi.fn(),
  getBytes: vi.fn(),
  extractTextOcr: vi.fn(),
  saveAttachment: vi.fn(),
  deleteAttachment: vi.fn(),
  cleanup: vi.fn(),
}))

import { buildSystemPrompt, renderContextSection } from '../prompt.js'

function req(overrides: Partial<ChatRequest> = {}): ChatRequest {
  return {
    messages: [{ role: 'user', content: 'hi' }],
    model: 'ollama/test',
    mode: 'propose',
    ...overrides,
  }
}

const slideCtx: DocumentContext = {
  host: 'powerpoint',
  scope: 'slide',
  text: 'Quarterly results\nRevenue up 12%',
}

const deckCtx: DocumentContext = {
  host: 'powerpoint',
  scope: 'presentation',
  text: 'Slide 0: Quarter in review\n  Revenue up 12%\nSlide 1: Next steps',
  outline: '- [slide 0] Quarter in review\n- [slide 1] Next steps',
}

describe('renderContextSection (powerpoint)', () => {
  it('names the app PowerPoint and describes the slide scope', () => {
    const out = renderContextSection(slideCtx)!
    expect(out).toContain('working in PowerPoint')
    expect(out).toContain('slide the user is currently viewing')
    expect(out).not.toContain('working in Word')
  })

  it('describes the whole-deck scope in its own terms', () => {
    const out = renderContextSection(deckCtx)!
    expect(out).toContain('full deck, slide by slide')
  })

  it('labels the deck outline as a Presentation structure', () => {
    const out = renderContextSection(deckCtx)!
    expect(out).toContain('## Presentation structure')
    expect(out).toContain('[slide 0] Quarter in review')
  })

  it('tells the model to read specific slides when the deck is truncated', () => {
    const long: DocumentContext = {
      host: 'powerpoint',
      scope: 'presentation',
      text: 'x'.repeat(60_000),
    }
    const out = renderContextSection(long)!
    expect(out).toContain('[truncated]')
    expect(out).toContain('fetch specific slides')
  })

  it('keeps the host line for an attachment instead of claiming the live deck', () => {
    const attached: DocumentContext = {
      ...deckCtx,
      fileName: 'review.pptx',
      isAttachment: true,
    }
    const out = renderContextSection(attached)!
    expect(out).toContain('user attached a file')
    expect(out).not.toContain('working in PowerPoint')
  })
})

describe('buildSystemPrompt (powerpoint)', () => {
  it('adds the deck editing vocabulary and zero-based addressing', () => {
    const out = buildSystemPrompt({ req: req({ context: slideCtx }), hasTools: true })
    expect(out).toContain('EDIT MODE')
    expect(out).toContain('slide 0 is the first slide')
    expect(out).toContain('shape 0')
    expect(out).toContain('Tables are shapes')
  })

  it('states the limits that come from Office.js rather than improvising', () => {
    const out = buildSystemPrompt({ req: req({ context: deckCtx }), hasTools: true })
    expect(out).toContain('speaker notes')
    expect(out).toContain('animations')
    expect(out).toContain('masters or')
    expect(out).not.toContain('reordering slides')
  })

  it('describes reordering and slide size as supported', () => {
    const out = buildSystemPrompt({ req: req({ context: deckCtx }), hasTools: true })
    expect(out).toContain('move_slide')
    expect(out).toContain('set_slide_size')
    expect(out).toContain('final position')
  })

  it('does not leak the Word formatting notes into a deck', () => {
    const out = buildSystemPrompt({ req: req({ context: deckCtx }), hasTools: true })
    expect(out).not.toContain('colours, highlighting, styles')
  })

  it('does not add deck notes to a Word turn', () => {
    const wordCtx: DocumentContext = { host: 'word', scope: 'document', text: 'body' }
    const out = buildSystemPrompt({ req: req({ context: wordCtx }), hasTools: true })
    expect(out).toContain('colours, highlighting, styles')
    expect(out).not.toContain('speaker notes')
  })

  it('withholds tool guidance when the turn has no tools', () => {
    const out = buildSystemPrompt({ req: req({ context: slideCtx }), hasTools: false })
    expect(out).not.toContain('speaker notes')
    expect(out).not.toContain('EDIT MODE')
  })
})
