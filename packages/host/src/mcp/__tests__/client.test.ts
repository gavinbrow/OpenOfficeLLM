// Pictures in MCP tool results.
//
// callTool used to keep only the text parts of a result, so a molecule
// renderer that answered in pictures answered with nothing the model could
// see. These tests pin the two ways a picture now reaches the model: an image
// part is stored as a host attachment and named in the text, and a text part
// that is nothing but an image URL is fetched and stored the same way.
//
// A picture is stored under the type its bytes have, not the type the part
// declares: a server that labels a PNG as image/jpeg would otherwise have it
// reach a provider that checks the media type against the bytes and refuses.
//
// The attachment store and the download are replaced, so nothing touches the
// disk or the network. The client is real: its HTTP transport is driven
// through a stubbed fetch, the way a server's replies would.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'
import type { McpServerConfig } from '@openofficellm/shared'

const h = vi.hoisted(() => ({ save: vi.fn(), download: vi.fn() }))

vi.mock('../../attachments/store.js', () => ({ saveAttachment: h.save }))

vi.mock('../image-url.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../image-url.js')>()),
  downloadImage: h.download,
}))

vi.mock('../../logging.js', () => ({
  logger: { info: () => {}, warn: () => {}, debug: () => {}, error: () => {} },
}))

import { McpClient } from '../client.js'
import { MAX_IMAGE_BYTES } from '../image-url.js'

const SERVER: McpServerConfig = {
  id: 'charts',
  name: 'Chart server',
  transport: 'http',
  url: 'https://mcp.example/rpc',
  enabled: true,
}

/** A real 1×1 PNG, as an MCP server sends it. */
const TINY_PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
const TINY_PNG_BYTES = Buffer.from(TINY_PNG, 'base64')
const CHART_URL = 'https://cdn.example/chart.png'

const SKIPPED = '[image from tool skipped: invalid or larger than 20 MB]'

/** Make the server answer the next tools/call with this content. */
function answer(content: unknown[], isError = false): void {
  const body = JSON.stringify({ jsonrpc: '2.0', id: 1, result: { content, isError } })
  vi.stubGlobal(
    'fetch',
    vi.fn(async () => new Response(body, { headers: { 'content-type': 'application/json' } })),
  )
}

function call(content: unknown[], isError = false, tool = 'draw_chart') {
  answer(content, isError)
  return new McpClient(SERVER).callTool(tool, {})
}

/** Every file the store was asked to keep, in order. */
function stored() {
  return h.save.mock.calls.map(([file]) => file)
}

beforeEach(() => {
  h.save.mockReset()
  h.download.mockReset()
  h.save.mockImplementation((file) => ({
    id: `att-${file.name}`,
    fileName: file.name,
    mimeType: file.type,
    kind: 'image',
  }))
})

afterEach(() => {
  vi.unstubAllGlobals()
})

describe('callTool with text only', () => {
  it('joins the text parts and attaches nothing', async () => {
    const result = await call([
      { type: 'text', text: 'Quarterly revenue' },
      { type: 'text', text: 'Rows: 12' },
    ])

    expect(result).toStrictEqual({ content: 'Quarterly revenue\nRows: 12', isError: false })
    expect('attachments' in result).toBe(false)
    expect(h.save).not.toHaveBeenCalled()
    expect(h.download).not.toHaveBeenCalled()
  })

  it('says so when the tool returns no text', async () => {
    expect(await call([])).toStrictEqual({
      content: '(tool returned no textual content)',
      isError: false,
    })
  })

  it('keeps the error flag', async () => {
    const result = await call([{ type: 'text', text: 'Invalid SMILES' }], true)
    expect(result).toStrictEqual({ content: 'Invalid SMILES', isError: true })
  })

  it('ignores a part that is neither text nor an image', async () => {
    const result = await call([{ type: 'resource', resource: { uri: 'file:///a.csv' } }])
    expect(result.content).toBe('(tool returned no textual content)')
    expect(h.save).not.toHaveBeenCalled()
  })
})

describe('callTool with an image part', () => {
  it('stores the picture, names it in the text, and returns its ref', async () => {
    const result = await call([
      { type: 'text', text: 'Aspirin, C9H8O4' },
      { type: 'image', data: TINY_PNG, mimeType: 'image/png' },
    ])

    expect(result.content).toBe(
      'Aspirin, C9H8O4\n[attached image: mcp-charts-draw_chart-1.png (id: att-mcp-charts-draw_chart-1.png)]',
    )
    expect(result.attachments).toEqual([
      {
        id: 'att-mcp-charts-draw_chart-1.png',
        fileName: 'mcp-charts-draw_chart-1.png',
        kind: 'image',
        mimeType: 'image/png',
        tokenEstimate: 0,
      },
    ])
    const [file] = stored()
    expect(file.name).toBe('mcp-charts-draw_chart-1.png')
    expect(file.type).toBe('image/png')
    expect(file.buffer.equals(TINY_PNG_BYTES)).toBe(true)
    // Bytes that arrive in the result are not fetched.
    expect(h.download).not.toHaveBeenCalled()
  })

  it('is the whole result when the tool returns nothing but a picture', async () => {
    const result = await call([{ type: 'image', data: TINY_PNG, mimeType: 'image/png' }])

    expect(result.content).toBe(
      '[attached image: mcp-charts-draw_chart-0.png (id: att-mcp-charts-draw_chart-0.png)]',
    )
    expect(result.attachments).toHaveLength(1)
  })

  it('names the file after the server, the tool, the part and the type', async () => {
    for (const [mimeType, bytes, extension] of [
      ['image/png', TINY_PNG_BYTES, 'png'],
      ['image/jpeg', Buffer.from([0xff, 0xd8, 0xff, 0xe0]), 'jpg'],
      ['image/gif', Buffer.from('GIF89a'), 'gif'],
      ['image/webp', Buffer.from('RIFF\x00\x00\x00\x00WEBP'), 'webp'],
      ['image/svg+xml', Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"/>'), 'svg'],
      ['image/bmp', Buffer.from('BM\x00\x00'), 'bin'],
    ]) {
      h.save.mockClear()
      const part = { type: 'image', data: bytes.toString('base64'), mimeType }
      await call([part], false, 'draw.chart:2')

      expect(stored()[0].name).toBe(`mcp-charts-draw-chart-2-0.${extension}`)
    }
  })

  it('stores a picture under the type its bytes have, not the one the part declares', async () => {
    // The AntV chart server labels a PNG as image/jpeg.
    const result = await call([{ type: 'image', data: TINY_PNG, mimeType: 'image/jpeg' }])

    expect(result.content).toBe(
      '[attached image: mcp-charts-draw_chart-0.png (id: att-mcp-charts-draw_chart-0.png)]',
    )
    expect(result.attachments).toEqual([
      {
        id: 'att-mcp-charts-draw_chart-0.png',
        fileName: 'mcp-charts-draw_chart-0.png',
        kind: 'image',
        mimeType: 'image/png',
        tokenEstimate: 0,
      },
    ])
    expect(stored()[0].name).toBe('mcp-charts-draw_chart-0.png')
    expect(stored()[0].type).toBe('image/png')
  })

  it('keeps the declared type of a picture whose bytes it cannot recognise', async () => {
    const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"/>')
    const result = await call([
      { type: 'image', data: svg.toString('base64'), mimeType: 'image/svg+xml' },
    ])

    expect(stored()[0].name).toBe('mcp-charts-draw_chart-0.svg')
    expect(stored()[0].type).toBe('image/svg+xml')
    expect(result.attachments?.[0].mimeType).toBe('image/svg+xml')
  })

  it('numbers several pictures from one call apart', async () => {
    const image = { type: 'image', data: TINY_PNG, mimeType: 'image/png' }
    const result = await call([image, { type: 'text', text: 'and' }, image])

    expect(stored().map((file) => file.name)).toEqual([
      'mcp-charts-draw_chart-0.png',
      'mcp-charts-draw_chart-2.png',
    ])
    expect(result.content).toBe(
      '[attached image: mcp-charts-draw_chart-0.png (id: att-mcp-charts-draw_chart-0.png)]\nand\n[attached image: mcp-charts-draw_chart-2.png (id: att-mcp-charts-draw_chart-2.png)]',
    )
  })

  it('accepts base64 that arrives line-wrapped', async () => {
    const wrapped = TINY_PNG.replace(/(.{20})/g, '$1\n')
    await call([{ type: 'image', data: wrapped, mimeType: 'image/png' }])

    expect(stored()[0].buffer.equals(TINY_PNG_BYTES)).toBe(true)
  })

  it('skips an image part that is not a usable image', async () => {
    for (const part of [
      { type: 'image', mimeType: 'image/png', data: 'not base64!' },
      { type: 'image', mimeType: 'image/png', data: '====' },
      { type: 'image', mimeType: 'text/plain', data: TINY_PNG },
      { type: 'image', mimeType: 'image/png', data: '' },
      { type: 'image' },
    ]) {
      h.save.mockClear()
      const result = await call([part])

      expect(result.content).toBe(SKIPPED)
      expect('attachments' in result).toBe(false)
      expect(h.save).not.toHaveBeenCalled()
    }
  })

  it('skips a picture over 20 MB and keeps one exactly at the cap', async () => {
    const tooLarge = Buffer.alloc(MAX_IMAGE_BYTES + 1).toString('base64')
    const skipped = await call([{ type: 'image', data: tooLarge, mimeType: 'image/png' }])

    expect(skipped.content).toBe(SKIPPED)
    expect(h.save).not.toHaveBeenCalled()

    const atCap = Buffer.alloc(MAX_IMAGE_BYTES).toString('base64')
    const kept = await call([{ type: 'image', data: atCap, mimeType: 'image/png' }])

    expect(kept.content).toBe(
      '[attached image: mcp-charts-draw_chart-0.png (id: att-mcp-charts-draw_chart-0.png)]',
    )
    expect(stored()[0].buffer.byteLength).toBe(MAX_IMAGE_BYTES)
  })

  it('keeps the text around a skipped picture', async () => {
    const result = await call([
      { type: 'text', text: 'Before' },
      { type: 'image', mimeType: 'image/png', data: 'not base64!' },
      { type: 'text', text: 'After' },
    ])

    expect(result.content).toBe(`Before\n${SKIPPED}\nAfter`)
  })
})

describe('callTool with an image URL', () => {
  beforeEach(() => {
    h.download.mockResolvedValue({ buffer: TINY_PNG_BYTES, mimeType: 'image/png' })
  })

  it('fetches a text part that is only a URL and stores the picture', async () => {
    const result = await call([{ type: 'text', text: CHART_URL }])

    expect(h.download).toHaveBeenCalledWith(CHART_URL)
    expect(result.content).toBe(
      `${CHART_URL}\n[attached image: mcp-charts-draw_chart-0.png (id: att-mcp-charts-draw_chart-0.png, from ${CHART_URL})]`,
    )
    expect(result.attachments).toEqual([
      {
        id: 'att-mcp-charts-draw_chart-0.png',
        fileName: 'mcp-charts-draw_chart-0.png',
        kind: 'image',
        mimeType: 'image/png',
        tokenEstimate: 0,
      },
    ])
    expect(stored()[0].buffer.equals(TINY_PNG_BYTES)).toBe(true)
  })

  it('leaves the URL as text when the picture cannot be fetched', async () => {
    h.download.mockResolvedValue(null)
    const result = await call([{ type: 'text', text: CHART_URL }])

    expect(result).toStrictEqual({ content: CHART_URL, isError: false })
    expect(h.save).not.toHaveBeenCalled()
  })

  it('does not fetch a URL that is only part of what the tool said', async () => {
    // Only a part that is a URL and nothing else is fetched.
    for (const text of [`Chart: ${CHART_URL}`, `${CHART_URL}\nLegend: revenue`]) {
      h.download.mockClear()
      const result = await call([{ type: 'text', text }])

      expect(result.content).toBe(text)
      expect(h.download).not.toHaveBeenCalled()
    }
  })

  it('keeps the URL, its picture and the other parts in order', async () => {
    const result = await call([
      { type: 'text', text: CHART_URL },
      { type: 'text', text: 'Legend: revenue' },
      { type: 'image', data: TINY_PNG, mimeType: 'image/png' },
    ])

    expect(result.content).toBe(
      `${CHART_URL}\n[attached image: mcp-charts-draw_chart-0.png (id: att-mcp-charts-draw_chart-0.png, from ${CHART_URL})]\nLegend: revenue\n[attached image: mcp-charts-draw_chart-2.png (id: att-mcp-charts-draw_chart-2.png)]`,
    )
    expect(result.attachments?.map((a) => a.fileName)).toEqual([
      'mcp-charts-draw_chart-0.png',
      'mcp-charts-draw_chart-2.png',
    ])
  })
})
