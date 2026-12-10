import { describe, it, expect, vi, afterEach } from 'vitest'
import { OllamaAdapter } from '../ollama.js'

// supportsVision is the one place the adapter learns what a single model can
// do: /api/tags does not say, so each model is asked individually. Every
// failure mode has to land on "no vision", which sends images through OCR —
// the answer that still works.

function showResponse(capabilities: unknown, status = 200): Response {
  return new Response(JSON.stringify({ capabilities }), {
    status,
    headers: { 'content-type': 'application/json' },
  })
}

function stubShow(capabilities: unknown, status = 200) {
  const fetchMock = vi.fn().mockResolvedValue(showResponse(capabilities, status))
  vi.stubGlobal('fetch', fetchMock)
  return fetchMock
}

afterEach(() => {
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

describe('OllamaAdapter.supportsVision', () => {
  it('asks /api/show for the model by its local name', async () => {
    const fetchMock = stubShow(['completion', 'tools', 'vision'])
    const adapter = new OllamaAdapter({ baseUrl: 'http://127.0.0.1:11434/' })

    await expect(adapter.supportsVision('ollama/llava:7b')).resolves.toBe(true)

    expect(fetchMock).toHaveBeenCalledTimes(1)
    const [url, init] = fetchMock.mock.calls[0] as [string, RequestInit]
    expect(url).toBe('http://127.0.0.1:11434/api/show')
    expect(init.method).toBe('POST')
    expect(JSON.parse(init.body as string)).toEqual({ model: 'llava:7b' })
  })

  it('returns false for a model whose capabilities leave vision out', async () => {
    stubShow(['completion', 'tools'])
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/qwen3')).resolves.toBe(false)
  })

  it('returns false when Ollama cannot be reached', async () => {
    vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new TypeError('fetch failed')))
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/llava')).resolves.toBe(false)
  })

  it('returns false on a non-OK status', async () => {
    stubShow([], 404)
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/missing')).resolves.toBe(false)
  })

  it('returns false when the response has no capabilities array', async () => {
    stubShow('vision')
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/odd')).resolves.toBe(false)
  })

  it('asks once per model and reuses the answer', async () => {
    const fetchMock = stubShow(['vision'])
    const adapter = new OllamaAdapter()

    await adapter.supportsVision('ollama/llava')
    await adapter.supportsVision('ollama/llava')

    expect(fetchMock).toHaveBeenCalledTimes(1)
  })

  it('keeps models apart in the cache', async () => {
    stubShow(['completion'])
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/llava')).resolves.toBe(false)
    stubShow(['vision'])
    await expect(adapter.supportsVision('ollama/bakllava')).resolves.toBe(true)
  })

  // A lookup that failed says nothing about the model. Caching that false
  // would keep a vision model on OCR until the host restarts, all because
  // Ollama was down the first time it was asked.
  it('asks again after a failed lookup', async () => {
    vi.stubGlobal('fetch', vi.fn().mockRejectedValueOnce(new TypeError('fetch failed')))
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/llava')).resolves.toBe(false)
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(showResponse(['vision'])))
    await expect(adapter.supportsVision('ollama/llava')).resolves.toBe(true)
  })

  // An Ollama that accepts the connection and then stays silent used to hold
  // the turn open for as long as it liked.
  it('gives up on a /api/show that never answers, without caching that answer', async () => {
    // Keep the real timeout, on a clock the test need not wait five seconds for.
    const realTimeout = AbortSignal.timeout.bind(AbortSignal)
    const timeout = vi
      .spyOn(AbortSignal, 'timeout')
      .mockImplementation((ms) => realTimeout(ms === 5000 ? 50 : ms))
    vi.stubGlobal(
      'fetch',
      vi.fn(
        (_url: string, init?: RequestInit) =>
          new Promise<Response>((_resolve, reject) => {
            init?.signal?.addEventListener('abort', () => reject(init.signal?.reason))
          }),
      ),
    )
    const adapter = new OllamaAdapter()

    await expect(adapter.supportsVision('ollama/llava')).resolves.toBe(false)

    expect(timeout).toHaveBeenCalledWith(5000)
    stubShow(['vision'])
    await expect(adapter.supportsVision('ollama/llava')).resolves.toBe(true)
  })
})
