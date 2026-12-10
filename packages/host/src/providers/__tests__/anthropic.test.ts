// Request-body shape of the Anthropic adapter.
//
// A tool result goes on the wire as a `tool_result` block on a user turn, and
// the host puts the image a tool attached on a user message right after the
// tool results. Sent as they are, that is two user turns in a row, so the
// adapter folds each run of them into one turn.

import { describe, it, expect, vi, afterEach } from 'vitest'
import type { ChatMessage, ChatRequest } from '@openofficellm/shared'

vi.mock('../credentials.js', () => ({
  providerApiKey: () => 'test-key',
}))

import { AnthropicAdapter } from '../anthropic.js'

type AnthropicBlock =
  | { type: 'tool_result'; tool_use_id: string; content: string }
  | { type: 'text'; text: string }
  | { type: 'image'; source: { type: 'base64'; media_type: string; data: string } }

interface AnthropicBody {
  messages: Array<{ role: string; content: AnthropicBlock[] | string }>
}

function sseResponse(event: string, data: unknown): Response {
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      const frame = `event: ${event}\ndata: ${JSON.stringify(data)}\n\n`
      controller.enqueue(new TextEncoder().encode(frame))
      controller.close()
    },
  })
  return new Response(body, { status: 200, headers: { 'content-type': 'text/event-stream' } })
}

const BASE: Omit<ChatRequest, 'messages'> = {
  model: 'anthropic/claude-sonnet-5',
  mode: 'agentic',
}

/** Stream `messages` past a stubbed upstream and return the body it sent. */
async function send(messages: ChatMessage[]): Promise<AnthropicBody> {
  let captured: AnthropicBody | null = null
  vi.stubGlobal(
    'fetch',
    vi.fn(async (_url: string, init?: RequestInit) => {
      captured = JSON.parse(String(init?.body)) as AnthropicBody
      return sseResponse('message_stop', { type: 'message_stop' })
    }),
  )
  const events = new AnthropicAdapter().stream({ ...BASE, messages }, new AbortController().signal)
  for await (const _ev of events) {
    void _ev
  }
  return captured!
}

afterEach(() => vi.unstubAllGlobals())

const user: ChatMessage = { role: 'user', content: 'what is on the slide?' }

const IMAGE = { type: 'image', mimeType: 'image/png', data: 'cHg=' } as const

/** A tool result that carries no image of its own. */
function toolResult(id: string): ChatMessage {
  return { role: 'tool', content: `Slide ${id}`, toolCallId: id, toolName: 'read_slide' }
}

/** An assistant turn that called `read_slide` once for each id. */
function toolCalls(...ids: string[]): ChatMessage {
  return {
    role: 'assistant',
    content: '',
    toolCalls: ids.map((id) => ({ id, name: 'read_slide', arguments: '{}' })),
  }
}

/** The user message the host inserts after a run of tool results, carrying
 *  the images they attached. */
function imageMessage(count: number): ChatMessage {
  return {
    role: 'user',
    content: [
      ...Array.from({ length: count }, () => IMAGE),
      { type: 'text', text: `[Images attached by tool read_slide: ${count} files]` },
    ],
  }
}

const TOOL_RESULT = (id: string): AnthropicBlock => ({
  type: 'tool_result',
  tool_use_id: id,
  content: `Slide ${id}`,
})
const IMAGE_BLOCK: AnthropicBlock = {
  type: 'image',
  source: { type: 'base64', media_type: 'image/png', data: 'cHg=' },
}
const LABEL = (count: number): AnthropicBlock => ({
  type: 'text',
  text: `[Images attached by tool read_slide: ${count} files]`,
})

// The adapter puts a message's text blocks ahead of its image blocks, so the
// image message arrives as its label followed by the images.
describe('AnthropicAdapter user turns', () => {
  it('puts a tool result and the image message after it in one user turn, in order', async () => {
    const { messages } = await send([user, toolCalls('c1'), toolResult('c1'), imageMessage(1)])

    expect(messages.map((m) => m.role)).toEqual(['user', 'assistant', 'user'])
    expect(messages[2].content).toEqual([TOOL_RESULT('c1'), LABEL(1), IMAGE_BLOCK])
  })

  it('keeps the results of a parallel run and their images in one user turn', async () => {
    const { messages } = await send([
      user,
      toolCalls('c1', 'c2'),
      toolResult('c1'),
      toolResult('c2'),
      imageMessage(2),
    ])

    expect(messages.map((m) => m.role)).toEqual(['user', 'assistant', 'user'])
    expect(messages[2].content).toEqual([
      TOOL_RESULT('c1'),
      TOOL_RESULT('c2'),
      LABEL(2),
      IMAGE_BLOCK,
      IMAGE_BLOCK,
    ])
  })

  it('leaves ordinary alternation as it was', async () => {
    const { messages } = await send([
      user,
      { role: 'assistant', content: 'A bar chart.' },
      { role: 'user', content: 'and the next slide?' },
    ])

    expect(messages).toEqual([
      { role: 'user', content: 'what is on the slide?' },
      { role: 'assistant', content: 'A bar chart.' },
      { role: 'user', content: 'and the next slide?' },
    ])
  })

  it('turns a plain-string user message into a text block when it merges', async () => {
    const { messages } = await send([{ role: 'user', content: 'look at this' }, imageMessage(1)])

    expect(messages).toHaveLength(1)
    expect(messages[0].content).toEqual([
      { type: 'text', text: 'look at this' },
      LABEL(1),
      IMAGE_BLOCK,
    ])
  })

  // The API rejects an empty text block, so an empty message adds nothing.
  it('drops an empty user message rather than emitting an empty text block', async () => {
    const { messages } = await send([{ role: 'user', content: '' }, imageMessage(1)])

    expect(messages).toHaveLength(1)
    expect(messages[0].content).toEqual([LABEL(1), IMAGE_BLOCK])
  })
})
