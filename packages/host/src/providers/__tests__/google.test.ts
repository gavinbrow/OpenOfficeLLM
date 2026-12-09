// Regression test for Gemini tool-result correlation.
//
// Gemini matches a functionResponse back to a functionDeclaration by NAME. The
// adapter used to send the opaque toolCallId there, which Gemini does not know
// about — the first tool round could look fine, then round 2 failed because the
// result belonged to no function.

import { describe, it, expect, vi, afterEach } from 'vitest'
import type { ChatRequest, StreamEvent } from '@openofficellm/shared'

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

    const toolTurn = body.contents[1]
    expect(toolTurn.parts[0].functionResponse!.name).toBe('read_selection')
  })
})
