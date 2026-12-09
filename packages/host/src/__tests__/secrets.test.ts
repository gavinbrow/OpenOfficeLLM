import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest'
import fs from 'node:fs'
import path from 'node:path'
import os from 'node:os'
import crypto from 'node:crypto'
import {
  setSecret,
  getSecret,
  deleteSecret,
  listConfigured,
  isFallbackMode,
  isSecretDeleted,
  listDeletedSecrets,
} from '../secrets.js'
import { resolveSecretsPath, ensureDirs } from '../paths.js'

const TMP_DIR = path.join(os.tmpdir(), `ool-test-${process.pid}-${Date.now()}`)

/** Build an `fb:` AES-GCM blob with an explicit key, mimicking what an older
 *  build wrote without a persisted key file. */
function fallbackBlob(key: Buffer, plaintext: string): string {
  const iv = crypto.randomBytes(16)
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv)
  const enc = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()])
  return [
    'fb',
    iv.toString('base64'),
    cipher.getAuthTag().toString('base64'),
    enc.toString('base64'),
  ].join(':')
}

/** The pre-fix derivation: hostname + username. */
function legacyKey(): Buffer {
  const machine = os.hostname() || 'fallback-host'
  const user = os.userInfo().username || 'fallback-user'
  return crypto.createHash('sha256').update(`openofficellm::${machine}::${user}`).digest()
}

// paths.ts picks its root per platform: %APPDATA% on Windows, $HOME on macOS.
// Redirect both so the suite exercises a throwaway store on every platform.
function withTempSecrets<T>(fn: () => T | Promise<T>): T | Promise<T> {
  const origAppData = process.env.APPDATA
  const origHome = process.env.HOME
  const tmpAppData = path.join(TMP_DIR, 'appdata')
  fs.mkdirSync(tmpAppData, { recursive: true })
  process.env.APPDATA = tmpAppData
  process.env.HOME = TMP_DIR
  try {
    return fn()
  } finally {
    process.env.APPDATA = origAppData
    process.env.HOME = origHome
    try {
      fs.rmSync(TMP_DIR, { recursive: true, force: true })
    } catch {
      // ignore
    }
  }
}

/** Asserts a file is owner-only (0600). POSIX only: Windows has no permission
 *  bits — fs.chmod there does no more than toggle the read-only flag and stat
 *  reports 0o666 — so on win32 the file's protection is the user profile's
 *  ACL and there is nothing to check. */
function expectOwnerOnly(filePath: string): void {
  if (process.platform === 'win32') return
  expect(fs.statSync(filePath).mode & 0o777).toBe(0o600)
}

describe('secrets', () => {
  beforeEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
  })
  afterEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
  })

  it('round-trips a secret (fallback or DPAPI)', async () => {
    await withTempSecrets(async () => {
      setSecret('anthropic', 'sk-test-key-123')
      const got = getSecret('anthropic')
      expect(got).toBe('sk-test-key-123')
    })
  })

  it('round-trips a secret when DPAPI is available', async () => {
    await withTempSecrets(async () => {
      // Force a DPAPI probe; on Windows this exercises the PowerShell path,
      // on other platforms the AES fallback is used.
      setSecret('anthropic', 'sk-dpapi-roundtrip-456')
      if (!isFallbackMode()) {
        const file = fs.readFileSync(resolveSecretsPath(), 'utf8')
        // New DPAPI blobs must be written with the 'dpapi:' prefix.
        expect(file).toContain('"dpapi:')
      }
      expect(getSecret('anthropic')).toBe('sk-dpapi-roundtrip-456')
    })
  })

  it('an existing fb: blob still decrypts when DPAPI is available', async () => {
    await withTempSecrets(async () => {
      // Simulate an existing user's secrets file written by a previous build
      // that only ever used the AES fallback. We construct an 'fb:' blob
      // directly with a fixed key, bypassing setSecret (which would write
      // 'dpapi:' when DPAPI is available).
      const { resolveSecretsPath, ensureDirs } = await import('../paths.js')
      ensureDirs()
      const storePath = resolveSecretsPath()

      const fallbackKey = 'ool-test-fallback-key-32-bytes-long!!'
      process.env.OPENOFFICELLM_SECRETS_FALLBACK_KEY = fallbackKey
      const crypto = await import('node:crypto')
      const iv = crypto.randomBytes(16)
      const cipher = crypto.createCipheriv(
        'aes-256-gcm',
        Buffer.from(fallbackKey, 'utf8').subarray(0, 32),
        iv,
      )
      const enc = Buffer.concat([cipher.update('sk-legacy-fb-blob', 'utf8'), cipher.final()])
      const tag = cipher.getAuthTag()
      const blob = [
        'fb',
        iv.toString('base64'),
        tag.toString('base64'),
        enc.toString('base64'),
      ].join(':')
      fs.writeFileSync(storePath, JSON.stringify({ legacy: blob }, null, 2), {
        encoding: 'utf8',
        mode: 0o600,
      })

      // Reading must dispatch on the 'fb:' prefix and succeed regardless of
      // whether DPAPI is currently available on this host.
      expect(getSecret('legacy')).toBe('sk-legacy-fb-blob')

      delete process.env.OPENOFFICELLM_SECRETS_FALLBACK_KEY
    })
  })

  it('listConfigured returns IDs only, never values', async () => {
    await withTempSecrets(async () => {
      setSecret('anthropic', 'sk-secret-value-aaa')
      setSecret('openai', 'sk-secret-value-bbb')
      const ids = listConfigured()
      expect(ids).toContain('anthropic')
      expect(ids).toContain('openai')
      expect(ids.every((id) => typeof id === 'string')).toBe(true)
      const file = fs.readFileSync(resolveSecretsPath(), 'utf8')
      expect(file).not.toContain('sk-secret-value-aaa')
      expect(file).not.toContain('sk-secret-value-bbb')
    })
  })

  it('deleteSecret removes a secret', async () => {
    await withTempSecrets(async () => {
      setSecret('groq', 'gsk_test')
      expect(deleteSecret('groq')).toBe(true)
      expect(getSecret('groq')).toBeNull()
      expect(listConfigured()).not.toContain('groq')
    })
  })

  it('deleteSecret returns false for missing secret', async () => {
    await withTempSecrets(async () => {
      expect(deleteSecret('nope')).toBe(false)
    })
  })

  it('getSecret returns null for missing secret', async () => {
    await withTempSecrets(async () => {
      expect(getSecret('missing')).toBeNull()
    })
  })

  it('secret never appears in a serialized response object', async () => {
    await withTempSecrets(async () => {
      setSecret('anthropic', 'sk-leak-check-xyz')
      const sampleResponse = {
        ok: true,
        configured: true,
      }
      const serialized = JSON.stringify(sampleResponse)
      expect(serialized).not.toContain('sk-leak-check-xyz')
      const ids = listConfigured()
      const idsSerialized = JSON.stringify(ids)
      expect(idsSerialized).not.toContain('sk-leak-check-xyz')
    })
  })

  it('isFallbackMode returns a boolean', async () => {
    await withTempSecrets(async () => {
      expect(typeof isFallbackMode()).toBe('boolean')
    })
  })

  it('overwrites an existing secret', async () => {
    await withTempSecrets(async () => {
      setSecret('anthropic', 'first-key')
      setSecret('anthropic', 'second-key')
      expect(getSecret('anthropic')).toBe('second-key')
      expect(listConfigured().filter((id) => id === 'anthropic').length).toBe(1)
    })
  })
})

// B3: deletions must survive a restart, or the opencode auth sync restores the
// key on every host start.
describe('secret deletion tombstones', () => {
  beforeEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
  })
  afterEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
  })

  it('persists a tombstone next to the store when a secret is deleted', () => {
    withTempSecrets(() => {
      setSecret('groq', 'gsk_test')
      expect(deleteSecret('groq')).toBe(true)
      expect(getSecret('groq')).toBeNull()
      expect(isSecretDeleted('groq')).toBe(true)
      expect(listDeletedSecrets()).toContain('groq')
      // On disk, 0600, beside the secrets store — not in memory only.
      const tombstonePath = path.join(path.dirname(resolveSecretsPath()), 'secrets.deleted.json')
      expect(fs.existsSync(tombstonePath)).toBe(true)
      expectOwnerOnly(tombstonePath)
    })
  })

  it('clears the tombstone when the key is set again', () => {
    withTempSecrets(() => {
      setSecret('groq', 'first')
      deleteSecret('groq')
      expect(isSecretDeleted('groq')).toBe(true)
      setSecret('groq', 'second')
      expect(isSecretDeleted('groq')).toBe(false)
      expect(getSecret('groq')).toBe('second')
    })
  })
})

// B4: the fallback encryption key must not be derived from the hostname.
describe('fallback encryption key persistence', () => {
  beforeEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
  })
  afterEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
  })

  it('migrates hostname-derived blobs to a persisted key and survives a rename', () => {
    withTempSecrets(() => {
      ensureDirs()
      const storePath = resolveSecretsPath()
      const legacyBlob = fallbackBlob(legacyKey(), 'sk-legacy-value')
      fs.writeFileSync(storePath, JSON.stringify({ anthropic: legacyBlob }, null, 2), {
        encoding: 'utf8',
        mode: 0o600,
      })

      // Any fallback operation materialises the persisted key and migrates
      // existing blobs that decrypt under the old hostname derivation.
      setSecret('groq', 'gsk-other')
      expect(getSecret('anthropic')).toBe('sk-legacy-value')

      const stored = JSON.parse(fs.readFileSync(storePath, 'utf8')) as Record<string, string>
      expect(stored.anthropic).not.toBe(legacyBlob)

      const keyPath = path.join(path.dirname(storePath), 'secrets.key')
      expect(fs.existsSync(keyPath)).toBe(true)
      expectOwnerOnly(keyPath)

      // A DHCP/Bonjour rename changes os.hostname(); decryption must not care.
      const spy = vi.spyOn(os, 'hostname').mockReturnValue('Renamed-Mac-2')
      try {
        expect(getSecret('anthropic')).toBe('sk-legacy-value')
        expect(getSecret('groq')).toBe('gsk-other')
      } finally {
        spy.mockRestore()
      }
    })
  })

  it('decrypts a newly stored secret across a hostname change', () => {
    withTempSecrets(() => {
      setSecret('anthropic', 'sk-rename-stable')
      const spy = vi.spyOn(os, 'hostname').mockReturnValue('Renamed-Mac-2')
      try {
        expect(getSecret('anthropic')).toBe('sk-rename-stable')
      } finally {
        spy.mockRestore()
      }
    })
  })
})
