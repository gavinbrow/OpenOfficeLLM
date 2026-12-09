// Regression tests for the attachment download response and the upload-time
// metadata guard.
//
// B1: `new Response(bytes.buffer)` sent Node's entire 8 KB Buffer pool for a
// small file — the file's bytes PLUS whatever else recently shared that pool
// (potentially a fragment of secrets.dat). B23: `getMeta(meta.id)!` in the
// upload path could throw mid-request if the attachment vanished.

import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest'
import fs from 'node:fs'
import path from 'node:path'
import os from 'node:os'

const TMP_DIR = path.join(os.tmpdir(), `ool-attach-response-${process.pid}-${Date.now()}`)

type ServerModule = typeof import('../server.js')
type StoreModule = typeof import('../attachments/store.js')

async function withTempHost<T>(
  fn: (server: ServerModule, store: StoreModule) => Promise<T> | T,
): Promise<T> {
  const origAppData = process.env.APPDATA
  const origHome = process.env.HOME
  const origXdg = process.env.XDG_CONFIG_HOME
  const appdata = path.join(TMP_DIR, 'appdata')
  fs.mkdirSync(appdata, { recursive: true })
  process.env.APPDATA = appdata
  process.env.HOME = TMP_DIR
  delete process.env.XDG_CONFIG_HOME
  // ATTACHMENTS_DIR is computed at module load, so both modules have to be
  // imported after the env redirect (and share the same fresh registry entry).
  vi.resetModules()
  try {
    const server = await import('../server.js')
    const store = await import('../attachments/store.js')
    return await fn(server, store)
  } finally {
    process.env.APPDATA = origAppData
    process.env.HOME = origHome
    if (origXdg === undefined) delete process.env.XDG_CONFIG_HOME
    else process.env.XDG_CONFIG_HOME = origXdg
    try {
      fs.rmSync(TMP_DIR, { recursive: true, force: true })
    } catch {
      // ignore
    }
  }
}

beforeEach(() => {
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
})
afterEach(() => {
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
})

describe('attachmentResponse', () => {
  it('returns exactly the attachment bytes for a small (<4 KB) file', async () => {
    await withTempHost(async (server, store) => {
      const content = Buffer.from('a small attachment payload', 'utf8')
      expect(content.byteLength).toBeLessThan(4096)
      const saved = store.saveAttachment({
        name: 'small.txt',
        type: 'text/plain',
        buffer: content,
      })
      const bytes = store.getBytes(saved.id)
      expect(bytes).not.toBeNull()

      const res = server.attachmentResponse(bytes!.buffer, store.getMeta(saved.id)!)
      const body = Buffer.from(await res.arrayBuffer())
      expect(body.byteLength).toBe(content.byteLength)
      expect(body.equals(content)).toBe(true)
      expect(res.headers.get('content-type')).toBe('text/plain')
      expect(res.headers.get('content-disposition')).toBe('attachment; filename="small.txt"')
    })
  })

  it('never sends the surrounding allocation pool for a subarray view', async () => {
    await withTempHost(async (server) => {
      // Reproduce the exact hazard deterministically: an 8 KB allocation whose
      // first bytes are the file and whose remainder is unrelated memory.
      const pool = Buffer.allocUnsafe(8192)
      pool.fill(0x7a) // "z" filler that must never reach the client
      const content = Buffer.from('tiny', 'utf8')
      const view = pool.subarray(0, content.byteLength)
      view.write(content.toString(), 0, 'utf8')

      const res = server.attachmentResponse(view, {
        mimeType: 'text/plain',
        fileName: 'tiny.txt',
      })
      const body = Buffer.from(await res.arrayBuffer())
      expect(body.byteLength).toBe(content.byteLength)
      expect(body.toString('utf8')).toBe('tiny')
      expect(body.includes(Buffer.from([0x7a]))).toBe(false)
    })
  })

  it('defaults the content type when the stored mime type is empty', async () => {
    await withTempHost(async (server) => {
      const buf = Buffer.from('x')
      const res = server.attachmentResponse(buf, { mimeType: '', fileName: 'file' })
      expect(res.headers.get('content-type')).toBe('application/octet-stream')
    })
  })
})

describe('attachExtractedText', () => {
  it('returns false (rather than throwing) when the attachment is gone', async () => {
    await withTempHost(async (server) => {
      expect(server.attachExtractedText('no-such-attachment', 'text')).toBe(false)
    })
  })

  it('stores extracted text on a saved attachment', async () => {
    await withTempHost(async (server, store) => {
      const saved = store.saveAttachment({
        name: 'notes.txt',
        type: 'text/plain',
        buffer: Buffer.from('body', 'utf8'),
      })
      expect(server.attachExtractedText(saved.id, 'extracted text')).toBe(true)
      expect(store.getMeta(saved.id)!.text).toBe('extracted text')
    })
  })
})
