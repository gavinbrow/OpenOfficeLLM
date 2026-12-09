// Regression tests for the opencode adapter event stream.
//
// Two bugs: the stream was opened AFTER the prompt was sent, so every event
// emitted while that request was in flight (including a possible `done`) was
// lost; and the session filter treated "no sessionID field" as global, letting
// an event carrying only a FOREIGN `sessionId` through.

import { describe, it, expect, vi, afterEach } from 'vitest'
import type { ChatRequest, StreamEvent } from '@openofficellm/shared'
import { OpencodeAdapter } from '../opencode.js'

function sseResponse(frames: unknown[]): Response {
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      const enc = new TextEncoder()
      for (const f of frames) controller.enqueue(enc.encode(`data: ${JSON.stringify(f)}\n\n`))
      controller.close()
    },
  })
  return new Response(body, { status: 200, headers: { 'content-type': 'text/event-stream' } })
}

function jsonResponse(body: unknown): Response {
  return new Response(JSON.stringify(body), {
    status: 200,
    headers: { 'content-type': 'application/json' },
  })
}

const REQ: ChatRequest = {
  model: 'opencode/test-model',
  messages: [{ role: 'user', content: 'hello' }],
  mode: 'propose',
}

/** Wire a fake opencode server, recording request paths in order. */
function fakeServer(frames: unknown[]): { calls: string[]; fetchMock: ReturnType<typeof vi.fn> } {
  const calls: string[] = []
  const fetchMock = vi.fn(async (url: string) => {
    const p = new URL(url).pathname
    calls.push(p)
    if (p === '/session') return jsonResponse({ id: 'ses_1' })
    if (p === '/global/event') return sseResponse(frames)
    if (p === '/session/ses_1/prompt_async') return jsonResponse({ ok: true })
    throw new Error(`unexpected request: ${p}`)
  })
  vi.stubGlobal('fetch', fetchMock)
  return { calls, fetchMock }
}

async function collect(frames: unknown[]): Promise<{ calls: string[]; events: StreamEvent[] }> {
  const { calls } = fakeServer(frames)
  const events: StreamEvent[] = []
  const adapter = new OpencodeAdapter({ password: 'test' })
  for await (const ev of adapter.stream(REQ, new AbortController().signal)) events.push(ev)
  return { calls, events }
}

afterEach(() => vi.unstubAllGlobals())

describe('OpencodeAdapter event stream', () => {
  it('opens the event stream before sending the prompt', async () => {
    const { calls, events } = await collect([
      { type: 'message', text: 'early', sessionID: 'ses_1' },
      { type: 'done', sessionID: 'ses_1' },
    ])

    const eventIndex = calls.indexOf('/global/event')
    const promptIndex = calls.indexOf('/session/ses_1/prompt_async')
    expect(eventIndex).toBeGreaterThanOrEqual(0)
    expect(promptIndex).toBeGreaterThanOrEqual(0)
    expect(eventIndex).toBeLessThan(promptIndex)

    // The event emitted in the first frame is not lost.
    const deltas = events.flatMap((e) => (e.type === 'delta' ? [e.text] : []))
    expect(deltas).toEqual(['early'])
    expect(events.some((e) => e.type === 'done')).toBe(true)
  })

  it('drops events for another session even when only sessionId is set', async () => {
    const { events } = await collect([
      { type: 'message', text: 'ours', sessionID: 'ses_1' },
      { type: 'message', text: 'foreign-lowercase-field', sessionId: 'ses_other' },
      { type: 'message', text: 'foreign-uppercase-field', sessionID: 'ses_other' },
      { type: 'message', text: 'ours-lowercase-field', sessionId: 'ses_1' },
      { type: 'done', sessionID: 'ses_1' },
    ])

    const deltas = events.flatMap((e) => (e.type === 'delta' ? [e.text] : []))
    expect(deltas).toEqual(['ours', 'ours-lowercase-field'])
  })

  it('admits events that declare no session at all (server-level notices)', async () => {
    const { events } = await collect([
      { type: 'message', text: 'global-note' },
      { type: 'done', sessionID: 'ses_1' },
    ])
    expect(events.flatMap((e) => (e.type === 'delta' ? [e.text] : []))).toEqual(['global-note'])
  })

  it('reports an error when the event stream is unavailable', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url: string) => {
        const p = new URL(url).pathname
        if (p === '/session') return jsonResponse({ id: 'ses_1' })
        if (p === '/global/event') return new Response('nope', { status: 500 })
        throw new Error(`unexpected request: ${p}`)
      }),
    )
    const events: StreamEvent[] = []
    const adapter = new OpencodeAdapter({ password: 'test' })
    for await (const ev of adapter.stream(REQ, new AbortController().signal)) events.push(ev)
    expect(events).toHaveLength(1)
    expect(events[0]).toMatchObject({ type: 'error', code: 'upstream' })
  })
})
