// The decrypted-secret cache in getSecret().
//
// Decrypting a DPAPI secret costs a synchronous powershell.exe spawn, which
// blocks the whole event loop. getSecret() is called by every provider adapter
// on every model-list refresh, so without a cache a busy machine could stall
// the host long enough for Windows to kill it as a cross-process hang (WER
// AppHangXProcB1) — which is exactly what happened in the field.
//
// The guarantee under test is therefore about *spawn count*, not correctness of
// the crypto: repeated reads of the same secret must spawn PowerShell no more
// than the first read did. child_process is mocked so this runs identically on
// every platform, and process.platform is forced to win32 so the DPAPI branch
// (rather than the spawn-free AES fallback) is the one exercised.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'
import fs from 'node:fs'
import path from 'node:path'
import os from 'node:os'

const spawns = { count: 0 }

vi.mock('node:child_process', () => ({
  execFileSync: (_cmd: string, _args: string[], opts: { input?: string }) => {
    spawns.count++
    // Stand in for the real DPAPI script: pull the base64 payload back out of
    // the generated PowerShell and echo it. Protect/unprotect as identity is
    // enough — this test measures spawns, not ciphertext.
    const m = /FromBase64String\('([^']*)'\)/.exec(opts.input ?? '')
    return (m?.[1] ?? '') + '\n'
  },
}))

const TMP_DIR = path.join(os.tmpdir(), `ool-cache-${process.pid}-${Date.now()}`)
const realPlatform = process.platform
let origAppData: string | undefined
let origHome: string | undefined

beforeEach(() => {
  vi.resetModules()
  spawns.count = 0
  Object.defineProperty(process, 'platform', { value: 'win32', configurable: true })
  origAppData = process.env.APPDATA
  origHome = process.env.HOME
  const appdata = path.join(TMP_DIR, 'appdata')
  fs.mkdirSync(appdata, { recursive: true })
  process.env.APPDATA = appdata
  process.env.HOME = TMP_DIR
})

afterEach(() => {
  Object.defineProperty(process, 'platform', { value: realPlatform, configurable: true })
  process.env.APPDATA = origAppData
  process.env.HOME = origHome
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
})

describe('secret decryption cache', () => {
  it('does not spawn PowerShell again for repeated reads of the same secret', async () => {
    const { setSecret, getSecret } = await import('../secrets.js')

    setSecret('anthropic', 'sk-test-key-123')
    expect(getSecret('anthropic')).toBe('sk-test-key-123')

    const afterFirstRead = spawns.count
    expect(afterFirstRead).toBeGreaterThan(0) // the DPAPI branch really did run

    for (let i = 0; i < 10; i++) {
      expect(getSecret('anthropic')).toBe('sk-test-key-123')
    }
    expect(spawns.count).toBe(afterFirstRead)
  })

  it('re-decrypts after the stored value changes, so a rotated key is not stale', async () => {
    const { setSecret, getSecret } = await import('../secrets.js')

    setSecret('anthropic', 'first-key')
    expect(getSecret('anthropic')).toBe('first-key')

    // Keying the cache on the ciphertext blob is what makes this work: the new
    // blob simply misses. A provider-id key would have served 'first-key' here.
    setSecret('anthropic', 'second-key')
    expect(getSecret('anthropic')).toBe('second-key')
  })
})
