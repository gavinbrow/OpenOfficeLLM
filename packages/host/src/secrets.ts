import fs from 'node:fs'
import path from 'node:path'
import crypto from 'node:crypto'
import os from 'node:os'
import process from 'node:process'
import { execFileSync } from 'node:child_process'
import { resolveSecretsPath, ensureDirs } from './paths.js'
import { logger } from './logging.js'

const FALLBACK_ENV_KEY_ENV = 'OPENOFFICELLM_SECRETS_FALLBACK_KEY'

// DPAPI is Windows-only and is invoked through Windows PowerShell (.NET
// System.Security.Cryptography.ProtectedData). The payload is delivered via
// stdin only — never on the command line — because process command lines are
// readable by other users on Windows.
const DPAPI_PREFIX = 'dpapi:'
const FB_PREFIX = 'fb:'

let dpapiProbed = false
let dpapiAvailable = false
let fallbackMode = false

/**
 * Probe DPAPI availability exactly once on Windows by protecting a short
 * constant string. On any non-Windows platform, or if the probe throws, we
 * permanently switch to the AES fallback. Subsequent calls return the cached
 * result.
 */
function probeDpapi(): void {
  if (dpapiProbed) return
  dpapiProbed = true

  if (process.platform !== 'win32') {
    dpapiAvailable = false
    fallbackMode = true
    logger.info({ msg: 'secrets: non-Windows host; using AES fallback' })
    return
  }

  try {
    // The probe uses a fixed, non-secret string. The result is discarded.
    const probeB64 = Buffer.from('openofficellm-dpapi-probe', 'utf8').toString('base64')
    dpapiRun('protect', probeB64)
    dpapiAvailable = true
    fallbackMode = false
    logger.info({ msg: 'secrets: DPAPI available via PowerShell' })
  } catch (e) {
    dpapiAvailable = false
    fallbackMode = true
    logger.warn({
      msg: 'DPAPI probe failed; falling back to env-key encrypted file. API keys will NOT be DPAPI-protected.',
      error: String((e as Error).message ?? e),
    })
  }
}

/**
 * Run a DPAPI protect/unprotect operation via Windows PowerShell. The base64
 * payload is embedded in the script text that is fed to PowerShell over stdin;
 * it never appears on the command line.
 */
function dpapiRun(op: 'protect' | 'unprotect', base64Payload: string): string {
  const method = op === 'protect' ? 'Protect' : 'Unprotect'
  const script =
    `$ErrorActionPreference='Stop'\n` +
    `Add-Type -AssemblyName System.Security\n` +
    `$b=[Convert]::FromBase64String('${base64Payload}')\n` +
    `$r=[System.Security.Cryptography.ProtectedData]::${method}($b,$null,[System.Security.Cryptography.DataProtectionScope]::CurrentUser)\n` +
    `[Convert]::ToBase64String($r)\n`

  const out = execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', '-'], {
    input: script,
    encoding: 'utf8',
    windowsHide: true,
    timeout: 15000,
    maxBuffer: 8 * 1024 * 1024,
  })
  return out.trim()
}

// Used only when the key file cannot be written; keeps one run consistent.
let transientFallbackKey: Buffer | null = null

function getFallbackKey(): Buffer {
  const fromEnv = process.env[FALLBACK_ENV_KEY_ENV]
  if (fromEnv && fromEnv.length >= 32) {
    return Buffer.from(fromEnv, 'utf8').subarray(0, 32)
  }
  // The fallback key used to be derived from `hostname::username`. That is not
  // stable: a DHCP/Bonjour rename (`Name` → `Name-2`) changes the hostname and
  // every stored key becomes undecryptable. Instead, generate 32 random bytes
  // ONCE and persist them owner-only next to the store.
  const keyFile = fallbackKeyPath()
  const persisted = readPersistedFallbackKey(keyFile)
  if (persisted) return persisted

  const key = crypto.randomBytes(32)
  let persistedKey = false
  try {
    writePrivateFile(keyFile, key.toString('hex'))
    persistedKey = true
  } catch (e) {
    // Losing persistence is bad but not fatal for this run; blobs written now
    // simply will not decrypt after a restart. The old behaviour was worse:
    // they stopped decrypting after a hostname change anyway.
    logger.warn({
      msg: 'secrets: could not persist fallback key; secrets written this run will not survive a restart',
      path: keyFile,
      error: String((e as Error).message ?? e),
    })
  }
  // Only migrate once the new key is on disk: re-encrypting would otherwise
  // generate a second, different key for the rewritten blobs.
  if (persistedKey) {
    migrateLegacyFallbackBlobs(key)
    return key
  }
  // Persistence failed. Keep using the key we just generated for the rest of
  // this process, so a single run does not produce blobs under two different
  // keys (which would make even the current session's reads unreliable).
  transientFallbackKey ??= key
  return transientFallbackKey
}

function fallbackKeyPath(): string {
  return path.join(path.dirname(secretsPath()), 'secrets.key')
}

function readPersistedFallbackKey(file: string): Buffer | null {
  try {
    const text = fs.readFileSync(file, 'utf8').trim()
    if (/^[0-9a-f]{64}$/i.test(text)) return Buffer.from(text, 'hex')
    logger.warn({
      msg: 'secrets: fallback key file is malformed; generating a new key',
      path: file,
    })
    return null
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code !== 'ENOENT') {
      logger.warn({
        msg: 'secrets: fallback key file unreadable; generating a new key',
        path: file,
        error: String((e as Error).message ?? e),
      })
    }
    return null
  }
}

/** The pre-persisted-key derivation. Retained only so fallback blobs written by
 *  an older build can be migrated when they are next read. */
function legacyFallbackKey(): Buffer {
  const machine = os.hostname() || 'fallback-host'
  const user = os.userInfo().username || 'fallback-user'
  return crypto.createHash('sha256').update(`openofficellm::${machine}::${user}`).digest()
}

/** Re-encrypt every legacy `fb:` blob with the persisted key. Runs once per
 *  (store, key) pair; anything that still fails is left for the on-read
 *  migration in getSecret(). */
const migratedLegacyKeys = new Set<string>()

function migrateLegacyFallbackBlobs(key: Buffer): void {
  const marker = `${fallbackKeyPath()}:${key.toString('hex')}`
  if (migratedLegacyKeys.has(marker)) return
  migratedLegacyKeys.add(marker)

  const map = readStore()
  const legacy = legacyFallbackKey()
  let migrated = 0
  for (const [id, blob] of Object.entries(map)) {
    if (!blob.startsWith(FB_PREFIX)) continue
    try {
      const plain = decryptFallbackWithKey(blob, legacy)
      map[id] = encryptFallback(plain)
      migrated++
    } catch {
      // Already encrypted with the persisted key, or undecryptable either way.
    }
  }
  if (migrated > 0) {
    writeStore(map)
    logger.info({ msg: 'secrets: migrated hostname-derived secrets', count: migrated })
  }
}

/** Last-resort migration for a store that was not migrated eagerly (the key
 *  file already existed, or an earlier write failed). Returns the plaintext on
 *  success, having rewritten the blob with the persisted key. */
function migrateLegacyBlobOnRead(id: string, blob: string): string | null {
  if (!blob.startsWith(FB_PREFIX)) return null
  try {
    const plain = decryptFallbackWithKey(blob, legacyFallbackKey())
    const map = readStore()
    // Do not clobber a value another writer changed while we were decrypting.
    if (map[id] !== blob) return plain
    map[id] = encryptFallback(plain)
    writeStore(map)
    logger.info({ msg: 'secrets: migrated hostname-derived secret on read', providerId: id })
    return plain
  } catch {
    return null
  }
}

function encryptDpapi(plaintext: string): string {
  const buf = Buffer.from(plaintext, 'utf8').toString('base64')
  const enc = dpapiRun('protect', buf)
  return DPAPI_PREFIX + enc
}

function decryptDpapi(base64: string): string {
  const dec = dpapiRun('unprotect', base64)
  return Buffer.from(dec, 'base64').toString('utf8')
}

function encryptFallback(plaintext: string): string {
  const key = getFallbackKey()
  const iv = crypto.randomBytes(16)
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv)
  const enc = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()])
  const tag = cipher.getAuthTag()
  return ['fb', iv.toString('base64'), tag.toString('base64'), enc.toString('base64')].join(':')
}

function decryptFallback(blob: string): string {
  return decryptFallbackWithKey(blob, getFallbackKey())
}

function decryptFallbackWithKey(blob: string, key: Buffer): string {
  const parts = blob.split(':')
  if (parts.length !== 4 || parts[0] !== 'fb') {
    throw new Error('malformed fallback secret blob')
  }
  const iv = Buffer.from(parts[1], 'base64')
  const tag = Buffer.from(parts[2], 'base64')
  const enc = Buffer.from(parts[3], 'base64')
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, iv)
  decipher.setAuthTag(tag)
  const dec = Buffer.concat([decipher.update(enc), decipher.final()])
  return dec.toString('utf8')
}

type SecretMap = Record<string, string>

function secretsPath(): string {
  return resolveSecretsPath()
}

function readStore(): SecretMap {
  try {
    const raw = fs.readFileSync(secretsPath(), 'utf8').trim()
    if (!raw) return {}
    const parsed = JSON.parse(raw) as SecretMap
    if (typeof parsed !== 'object' || parsed === null) return {}
    return parsed
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return {}
    logger.warn({ msg: 'secrets store unreadable, starting fresh', error: String(e) })
    return {}
  }
}

function writePrivateFile(filePath: string, contents: string): void {
  ensureDirs()
  const tmp = filePath + '.tmp.' + process.pid
  fs.writeFileSync(tmp, contents, { encoding: 'utf8', mode: 0o600 })
  // writeFileSync's mode only applies when creating; be explicit so an
  // existing world-readable file is tightened too.
  fs.chmodSync(tmp, 0o600)
  try {
    fs.renameSync(tmp, filePath)
  } catch (e) {
    try {
      fs.copyFileSync(tmp, filePath)
      fs.unlinkSync(tmp)
    } catch {
      try {
        fs.unlinkSync(tmp)
      } catch {
        // ignore
      }
      throw e
    }
  }
  try {
    fs.chmodSync(filePath, 0o600)
  } catch {
    // ignore — writeFileSync already applied 0600 on most platforms
  }
}

function writeStore(map: SecretMap): void {
  writePrivateFile(secretsPath(), JSON.stringify(map, null, 2))
}

/**
 * Tombstones for explicitly deleted secret ids.
 *
 * `syncKeysFromOpencode()` restores any key that exists in opencode's
 * auth.json but is missing from the store — which is the right behaviour after
 * a corrupted store, and the wrong one after the user deliberately deletes a
 * key. Without a persisted record of the deletion, every host start
 * resurrected the key. The tombstone is cleared by setSecret().
 */
const TOMBSTONE_FILE = 'secrets.deleted.json'

function tombstonesPath(): string {
  return path.join(path.dirname(secretsPath()), TOMBSTONE_FILE)
}

function readTombstones(): string[] {
  try {
    const raw = fs.readFileSync(tombstonesPath(), 'utf8').trim()
    if (!raw) return []
    const parsed = JSON.parse(raw) as unknown
    return Array.isArray(parsed) ? parsed.filter((v): v is string => typeof v === 'string') : []
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return []
    logger.warn({ msg: 'secrets tombstones unreadable, ignoring', error: String(e) })
    return []
  }
}

function writeTombstones(ids: string[]): void {
  writePrivateFile(tombstonesPath(), JSON.stringify(ids, null, 2))
}

/**
 * Dispatch decryption based on the stored blob's prefix, never on whether
 * DPAPI currently works — so an existing 'fb:' secret still decrypts when
 * DPAPI is available, and a bare-base64 legacy DPAPI blob still decrypts
 * after the 'dpapi:' prefix was introduced.
 */
function decryptBlob(blob: string): string {
  if (blob.startsWith(FB_PREFIX)) {
    return decryptFallback(blob)
  }
  if (blob.startsWith(DPAPI_PREFIX)) {
    return decryptDpapi(blob.slice(DPAPI_PREFIX.length))
  }
  // Legacy bare-base64 DPAPI blob (pre-prefix). Try DPAPI unprotect.
  return decryptDpapi(blob)
}

/**
 * Decrypted-secret cache, keyed by the exact stored ciphertext blob.
 *
 * Decrypting a DPAPI secret costs a *synchronous* powershell.exe spawn (see
 * dpapiRun), which blocks the event loop for as long as PowerShell takes to
 * start — a few hundred ms idle, but seconds on a busy machine and up to the
 * 15s timeout. getSecret() sits on a hot path: every provider adapter reaches
 * it through providerApiKey() on every model-list refresh, so an uncached read
 * froze the entire host once per stored key per poll. Windows eventually
 * noticed and killed the process as a cross-process hang (WER AppHangXProcB1).
 *
 * Keying on the blob rather than the provider id makes the cache
 * self-invalidating: setSecret() writes fresh ciphertext, so the next read
 * misses and re-decrypts, and a deleted secret simply never matches. The
 * plaintext is no more exposed than it already is — getSecret() hands callers
 * the same string, and they hold it for the life of the request.
 */
const decryptCache = new Map<string, string>()

export function setSecret(providerId: string, key: string): void {
  const id = providerId.trim()
  if (!id) throw new Error('providerId required')
  if (!key) throw new Error('key required')
  probeDpapi()
  const map = readStore()
  map[id] = dpapiAvailable ? encryptDpapi(key) : encryptFallback(key)
  writeStore(map)
  // The user (or an import) has supplied a key again; the deletion record no
  // longer describes their intent.
  clearSecretTombstone(id)
}

export function getSecret(providerId: string): string | null {
  const id = providerId.trim()
  if (!id) return null
  const map = readStore()
  const blob = map[id]
  if (!blob) return null
  const cached = decryptCache.get(blob)
  if (cached !== undefined) return cached
  try {
    const plain = decryptBlob(blob)
    decryptCache.set(blob, plain)
    return plain
  } catch (e) {
    // A blob from an older build may have been encrypted with the
    // hostname-derived key. Migrate it now rather than reporting "no key".
    const migrated = migrateLegacyBlobOnRead(id, blob)
    if (migrated !== null) return migrated
    logger.error({ msg: 'secret decrypt failed', providerId: id, error: String(e) })
    return null
  }
}

export function deleteSecret(providerId: string): boolean {
  const id = providerId.trim()
  if (!id) return false
  // Record the deletion first: the opencode auth sync restores any key that is
  // in auth.json but missing from the store, so a plain delete resurrects on
  // the next host start.
  const tombstones = readTombstones()
  if (!tombstones.includes(id)) {
    writeTombstones([...tombstones, id].sort())
  }
  const map = readStore()
  if (!(id in map)) return false
  delete map[id]
  writeStore(map)
  return true
}

/** Ids the user has explicitly deleted; the opencode key sync skips them. */
export function listDeletedSecrets(): string[] {
  return readTombstones().sort()
}

export function isSecretDeleted(providerId: string): boolean {
  const id = providerId.trim()
  return id.length > 0 && readTombstones().includes(id)
}

function clearSecretTombstone(providerId: string): void {
  const tombstones = readTombstones()
  if (!tombstones.includes(providerId)) return
  writeTombstones(tombstones.filter((id) => id !== providerId))
}

export function listConfigured(): string[] {
  const map = readStore()
  return Object.keys(map).sort()
}

export function isFallbackMode(): boolean {
  if (!dpapiProbed) probeDpapi()
  return fallbackMode
}

export function secretsStoreExists(): boolean {
  try {
    fs.accessSync(secretsPath())
    return true
  } catch {
    return false
  }
}

export function redactSecretsFromObject<T>(obj: T): T {
  return obj
}
