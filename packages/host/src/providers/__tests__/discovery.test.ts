// Regression test for the 60-second discovery loop.
//
// Discovery probes local servers and registered whatever answered. Because the
// loop re-runs, a user-configured adapter under a probe id (notably Ollama with
// a custom base URL) was silently replaced by a freshly constructed default-URL
// instance on the next tick.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'
import { discoverProviders } from '../discovery.js'
import { registerProvider, getProvider, clearProviders } from '../registry.js'
import { OllamaAdapter } from '../ollama.js'

function okFetch(): void {
  vi.stubGlobal(
    'fetch',
    vi.fn(async () => new Response('ok', { status: 200 })),
  )
}

beforeEach(() => {
  clearProviders()
})

afterEach(() => {
  vi.unstubAllGlobals()
  clearProviders()
})

describe('discoverProviders', () => {
  it('never replaces an already-registered provider id', async () => {
    const configured = new OllamaAdapter()
    configured.setBaseUrl('http://192.0.2.10:11434')
    registerProvider(configured)
    okFetch()

    const found = await discoverProviders()

    expect(getProvider('ollama')).toBe(configured)
    expect(found.map((a) => a.id)).not.toContain('ollama')
  })

  it('keeps registering genuinely new discoveries', async () => {
    okFetch()
    const found = await discoverProviders()

    expect(found.map((a) => a.id).sort()).toEqual(['llama-cpp', 'lm-studio', 'ollama', 'opencode'])
    expect(getProvider('opencode')).toBeDefined()
    expect(getProvider('ollama')).toBeDefined()
  })

  it('does not probe ids that are already registered', async () => {
    registerProvider(new OllamaAdapter())
    const fetchMock = vi.fn(async () => new Response('ok', { status: 200 }))
    vi.stubGlobal('fetch', fetchMock)

    await discoverProviders()

    // Four probes exist; the registered Ollama id must not be probed again.
    expect(fetchMock).toHaveBeenCalledTimes(3)
  })
})
