// Regression test for Gemini tool-result correlation.
//
// Gemini matches a functionResponse back to a functionDeclaration by NAME. The
// adapter used to send the opaque toolCallId there, which Gemini does not know
// about — the first tool round could look fine, then round 2 failed because the
// result belonged to no function.

import { describe, it, expect, vi, afterEach } from 'vitest'
import type { ChatMessage, ChatRequest, StreamEvent } from '@openofficellm/shared'

vi.mock('../credentials.js', () => ({
  providerApiKey: () => 'test-key',
}))

import { GoogleAdapter } from '../google.js'

function sseResponse(frames: unknown[]): Response {
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      const enc = new TextEncoder()
      for (const f of frames) controller.enqueue(enc.encode(`data: ${JSON.stringify(f)}\n\n`))
      controller.enqueue(enc.encode('data: [DONE]\n\n'))
      controller.close()
    },
  })
  return new Response(body, { status: 200, headers: { 'content-type': 'text/event-stream' } })
}

interface GeminiPart {
  text?: string
  functionResponse?: { name: string; response: { result: string } }
  inline_data?: { mime_type: string; data: string }
}

interface GeminiBody {
  contents: Array<{ role: string; parts: GeminiPart[] }>
}

async function send(req: ChatRequest): Promise<{ body: GeminiBody; events: StreamEvent[] }> {
  let captured: GeminiBody | null = null
  vi.stubGlobal(
    'fetch',
    vi.fn(async (_url: string, init?: RequestInit) => {
      captured = JSON.parse(String(init?.body)) as GeminiBody
      return sseResponse([{ candidates: [{ content: { parts: [{ text: 'ok' }] } }] }])
    }),
  )
  const events: StreamEvent[] = []
  for await (const ev of new GoogleAdapter().stream(req, new AbortController().signal)) {
    events.push(ev)
  }
  return { body: captured!, events }
}

afterEach(() => vi.unstubAllGlobals())

const BASE: Omit<ChatRequest, 'messages'> = {
  model: 'google/gemini-2.0-flash',
  mode: 'agentic',
}

describe('GoogleAdapter tool results', () => {
  it('keys the functionResponse by the tool NAME, not the call id', async () => {
    const { body } = await send({
      ...BASE,
      messages: [
        { role: 'user', content: 'summarize the selection' },
        {
          role: 'assistant',
          content: '',
          toolCalls: [{ id: 'call_abc123', name: 'read_selection', arguments: '{}' }],
        },
        {
          role: 'tool',
          content: 'the selected text',
          toolCallId: 'call_abc123',
          toolName: 'read_selection',
        },
      ],
    })

    const toolTurn = body.contents[2]
    expect(toolTurn.role).toBe('user')
    expect(toolTurn.parts[0].functionResponse!.name).toBe('read_selection')
    expect(toolTurn.parts[0].functionResponse!.name).not.toBe('call_abc123')
    expect(toolTurn.parts[0].functionResponse!.response.result).toBe('the selected text')
  })

  it('falls back to the call id when no tool name was recorded', async () => {
    const { body } = await send({
      ...BASE,
      messages: [
        { role: 'user', content: 'go' },
        {
          role: 'assistant',
          content: '',
          toolCalls: [{ id: 'call_xyz', name: 'read_document', arguments: '{}' }],
        },
        { role: 'tool', content: 'result', toolCallId: 'call_xyz' },
      ],
    })

    const toolTurn = body.contents[2]
    expect(toolTurn.parts[0].functionResponse!.name).toBe('call_xyz')
  })

  it('still emits a functionResponse when only the tool name is present', async () => {
    const { body } = await send({
      ...BASE,
      messages: [
        { role: 'user', content: 'go' },
        { role: 'tool', content: 'result', toolName: 'read_selection' },
      ],
    })

    // The result directly follows a user message here, so it is folded into
    // that turn rather than getting one of its own.
    const [part] = body.contents.flatMap((c) => c.parts).filter((p) => p.functionResponse)
    expect(part.functionResponse!.name).toBe('read_selection')
  })
})

// A function response goes on the wire as a user turn, and the host puts the
// image a tool attached on a user message right after the tool results. Sent
// as they are, that is two user turns in a row, so the adapter folds each run
// of them into one turn.
describe('GoogleAdapter user turns', () => {
  const IMAGE = { type: 'image', mimeType: 'image/png', data: 'cHg=' } as const

  /** The user message the host inserts after a run of tool results. */
  function imageMessage(count: number): ChatMessage {
    return {
      role: 'user',
      content: [
        ...Array.from({ length: count }, () => IMAGE),
        { type: 'text', text: `[Images attached by read_slide: ${count} files]` },
      ],
    }
  }

  const TEXT = 'the selected text'
  const LABEL = (count: number): GeminiPart => ({
    text: `[Images attached by read_slide: ${count} files]`,
  })
  const RESPONSE = (name: string): GeminiPart => ({
    functionResponse: { name, response: { result: TEXT } },
  })
  const IMAGE_PART: GeminiPart = { inline_data: { mime_type: 'image/png', data: 'cHg=' } }

  it('puts a function response and the image message after it in one user turn, in order', async () => {
    const { body } = await send({
      ...BASE,
      messages: [
        { role: 'user', content: 'what is on the slide?' },
        {
          role: 'assistant',
          content: '',
          toolCalls: [{ id: 'call_abc123', name: 'read_slide', arguments: '{}' }],
        },
        { role: 'tool', content: TEXT, toolCallId: 'call_abc123', toolName: 'read_slide' },
        imageMessage(1),
      ],
    })

    // The adapter lists a message's text before its images.
    expect(body.contents.map((c) => c.role)).toEqual(['user', 'model', 'user'])
    expect(body.contents[2].parts).toEqual([RESPONSE('read_slide'), LABEL(1), IMAGE_PART])
  })

  it('keeps the responses of a parallel run and their images in one user turn', async () => {
    const { body } = await send({
      ...BASE,
      messages: [
        { role: 'user', content: 'what is on each slide?' },
        {
          role: 'assistant',
          content: '',
          toolCalls: [
            { id: 'call_1', name: 'read_slide', arguments: '{"slide":1}' },
            { id: 'call_2', name: 'read_chart', arguments: '{"slide":2}' },
          ],
        },
        { role: 'tool', content: TEXT, toolCallId: 'call_1', toolName: 'read_slide' },
        { role: 'tool', content: TEXT, toolCallId: 'call_2', toolName: 'read_chart' },
        imageMessage(2),
      ],
    })

    expect(body.contents.map((c) => c.role)).toEqual(['user', 'model', 'user'])
    expect(body.contents[2].parts).toEqual([
      RESPONSE('read_slide'),
      RESPONSE('read_chart'),
      LABEL(2),
      IMAGE_PART,
      IMAGE_PART,
    ])
  })

  it('leaves ordinary alternation as it was', async () => {
    const { body } = await send({
      ...BASE,
      messages: [
        { role: 'user', content: 'what is on the slide?' },
        { role: 'assistant', content: 'A bar chart.' },
        { role: 'user', content: 'and the next slide?' },
      ],
    })

    expect(body.contents).toEqual([
      { role: 'user', parts: [{ text: 'what is on the slide?' }] },
      { role: 'model', parts: [{ text: 'A bar chart.' }] },
      { role: 'user', parts: [{ text: 'and the next slide?' }] },
    ])
  })
})
