// Image download for MCP tool results: the guard on where the host will fetch.
//
// The host downloads whatever URL a tool hands back, from the user's machine.
// These tests pin the checks that keep that fetch pointed at public image
// URLs — the scheme, embedded credentials, the resolved address, and every
// redirect hop — with `fetch` and `dns.promises.lookup` replaced so that
// nothing leaves the process and no answer depends on the real network.
//
// They also pin what the host makes of the answer: a picture is stored under
// the type its bytes have, because a server's content type is only its claim.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'

const h = vi.hoisted(() => ({ lookup: vi.fn() }))

vi.mock('node:dns', () => ({ default: { promises: { lookup: h.lookup } } }))

import { downloadImage, MAX_IMAGE_BYTES, sniffImageMime } from '../image-url.js'

const PUBLIC_IP = '93.184.216.34'
const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const JPEG = Buffer.from([0xff, 0xd8, 0xff, 0xe0])
const GIF = Buffer.from('GIF89a')
const WEBP = Buffer.from('RIFF\x00\x00\x00\x00WEBP')
const IMAGE_URL = 'https://cdn.example/chart.png'

const fetchMock = vi.fn()

/** A 200 response with the given body and headers. A Response can be read
 *  once, so every call builds a fresh one. */
function response(body: Uint8Array | string | null = PNG, headers: Record<string, string> = {}) {
  return new Response(body, {
    status: 200,
    headers: { 'content-type': 'image/png', ...headers },
  })
}

function redirect(location: string) {
  return new Response(null, { status: 302, headers: { location } })
}

/** Make every fetch answer with a fresh response of this kind. */
function serve(body: Uint8Array | string | null = PNG, headers: Record<string, string> = {}) {
  fetchMock.mockImplementation(async () => response(body, headers))
}

/** Point every hostname at these addresses for the rest of the test. */
function resolvesTo(...addresses: string[]) {
  h.lookup.mockImplementation(async () =>
    addresses.map((address) => ({ address, family: address.includes(':') ? 6 : 4 })),
  )
}

beforeEach(() => {
  fetchMock.mockReset()
  h.lookup.mockReset()
  vi.stubGlobal('fetch', fetchMock)
  resolvesTo(PUBLIC_IP)
  serve()
})

afterEach(() => {
  vi.unstubAllGlobals()
})

describe('sniffImageMime', () => {
  it('names each type of picture from its first bytes', () => {
    expect(sniffImageMime(PNG)).toBe('image/png')
    expect(sniffImageMime(JPEG)).toBe('image/jpeg')
    expect(sniffImageMime(GIF)).toBe('image/gif')
    expect(sniffImageMime(Buffer.from('GIF87a'))).toBe('image/gif')
    expect(sniffImageMime(WEBP)).toBe('image/webp')
  })

  it('returns null for bytes that are no picture it recognises', () => {
    for (const buf of [
      Buffer.alloc(0),
      Buffer.from('<html></html>'),
      Buffer.from('BM\x00\x00'),
      Buffer.from('GIF88a'),
      Buffer.from('RIFF\x00\x00\x00\x00WAVE'),
      Buffer.from('RIFF\x00\x00\x00\x00'),
      // A signature that is cut short, or that does not start the bytes.
      PNG.subarray(0, 7),
      JPEG.subarray(0, 2),
      Buffer.concat([Buffer.from('\n'), PNG]),
    ]) {
      expect(sniffImageMime(buf)).toBeNull()
    }
  })
})

describe('downloadImage', () => {
  it('returns the image a public URL serves', async () => {
    const image = await downloadImage(IMAGE_URL)

    expect(image).not.toBeNull()
    expect(image!.buffer.equals(PNG)).toBe(true)
    expect(image!.mimeType).toBe('image/png')
    expect(fetchMock).toHaveBeenCalledTimes(1)
    expect(fetchMock.mock.calls[0][0]).toBe(IMAGE_URL)
    // Redirects are followed by hand so that each hop can be examined first.
    expect(fetchMock.mock.calls[0][1]).toMatchObject({ redirect: 'manual' })
    expect(fetchMock.mock.calls[0][1].signal).toBeInstanceOf(AbortSignal)
    expect(h.lookup).toHaveBeenCalledWith('cdn.example', { all: true })
  })

  it('accepts each raster type and ignores parameters on the content type', async () => {
    const pictures: Record<string, Buffer> = {
      'image/png': PNG,
      'image/jpeg': JPEG,
      'image/gif': GIF,
      'image/webp': WEBP,
    }
    for (const [header, mimeType] of [
      ['image/png', 'image/png'],
      ['image/jpeg', 'image/jpeg'],
      ['image/gif', 'image/gif'],
      ['image/webp', 'image/webp'],
      ['image/png; charset=binary', 'image/png'],
      ['Image/PNG', 'image/png'],
    ]) {
      serve(pictures[mimeType], { 'content-type': header })
      expect((await downloadImage(IMAGE_URL))?.mimeType).toBe(mimeType)
    }
  })

  it('names a mislabelled picture by its bytes', async () => {
    // The AntV chart server serves a PNG under image/jpeg.
    serve(PNG, { 'content-type': 'image/jpeg' })

    const image = await downloadImage(IMAGE_URL)
    expect(image?.mimeType).toBe('image/png')
    expect(image?.buffer.equals(PNG)).toBe(true)
  })

  it('allows http as well as https', async () => {
    expect(await downloadImage('http://cdn.example/chart.png')).not.toBeNull()
    expect(fetchMock.mock.calls[0][0]).toBe('http://cdn.example/chart.png')
  })
})

describe('downloadImage: addresses it will not fetch', () => {
  afterEach(() => {
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it('refuses a scheme other than http or https', async () => {
    for (const url of [
      'ftp://cdn.example/chart.png',
      'file:///etc/passwd',
      'data:image/png;base64,AAAA',
    ]) {
      expect(await downloadImage(url)).toBeNull()
    }
    expect(h.lookup).not.toHaveBeenCalled()
  })

  it('refuses a URL that carries credentials', async () => {
    for (const url of [
      'https://user:pass@cdn.example/chart.png',
      'https://user@cdn.example/chart.png',
    ]) {
      expect(await downloadImage(url)).toBeNull()
    }
    expect(h.lookup).not.toHaveBeenCalled()
  })

  it('refuses a string that is not a URL', async () => {
    expect(await downloadImage('not a url')).toBeNull()
  })

  it('refuses local hostnames without asking the resolver', async () => {
    for (const host of [
      'localhost',
      'LOCALHOST.',
      'charts.local',
      'service.internal',
      'x.localhost',
    ]) {
      expect(await downloadImage(`http://${host}/chart.png`)).toBeNull()
    }
    expect(h.lookup).not.toHaveBeenCalled()
  })

  it('refuses private, loopback and link-local IPv4 literals', async () => {
    for (const ip of [
      '0.0.0.0',
      '10.1.2.3',
      '100.64.0.1',
      '127.0.0.1',
      '169.254.169.254',
      '172.16.0.1',
      '172.31.255.254',
      '192.168.1.1',
      '224.0.0.1',
      '255.255.255.255',
    ]) {
      expect(await downloadImage(`http://${ip}/chart.png`)).toBeNull()
    }
    // A literal is judged as it stands; there is nothing to look up.
    expect(h.lookup).not.toHaveBeenCalled()
  })

  it('refuses private and link-local IPv6 literals, including IPv4-mapped ones', async () => {
    for (const ip of [
      '::',
      '::1',
      '::ffff:127.0.0.1',
      '::ffff:10.0.0.1',
      'fe80::1',
      'fc00::1',
      'fd12:3456:789a::1',
      'ff02::1',
    ]) {
      expect(await downloadImage(`http://[${ip}]/chart.png`)).toBeNull()
    }
    expect(h.lookup).not.toHaveBeenCalled()
  })

  it('refuses a name that resolves to a private address', async () => {
    resolvesTo('10.0.0.5')
    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses a name with a private address among public ones', async () => {
    resolvesTo(PUBLIC_IP, '192.168.0.2')
    expect(await downloadImage(IMAGE_URL)).toBeNull()

    resolvesTo(PUBLIC_IP, 'fd00::1')
    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses a name that does not resolve', async () => {
    h.lookup.mockRejectedValue(Object.assign(new Error('not found'), { code: 'ENOTFOUND' }))
    expect(await downloadImage(IMAGE_URL)).toBeNull()

    resolvesTo()
    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })
})

describe('downloadImage: the edges of the private ranges', () => {
  it('allows the public addresses either side of a private range', async () => {
    for (const ip of [
      '8.8.8.8',
      '100.63.255.255',
      '100.128.0.1',
      '126.255.255.255',
      '128.0.0.1',
      '169.253.0.1',
      '169.255.0.1',
      '172.15.255.255',
      '172.32.0.1',
      '192.167.0.1',
      '192.169.0.1',
    ]) {
      fetchMock.mockClear()
      expect(await downloadImage(`http://${ip}/chart.png`)).not.toBeNull()
      expect(fetchMock).toHaveBeenCalledTimes(1)
    }
  })

  it('allows public IPv6 and an IPv4-mapped public address', async () => {
    for (const ip of ['2001:db8::1', '2606:2800::1', '::ffff:8.8.8.8']) {
      fetchMock.mockClear()
      expect(await downloadImage(`http://[${ip}]/chart.png`)).not.toBeNull()
      expect(fetchMock).toHaveBeenCalledTimes(1)
    }
  })
})

describe('downloadImage: redirects', () => {
  it('follows a relative Location against the current URL', async () => {
    fetchMock.mockImplementationOnce(async () => redirect('charts/2.png'))

    expect(await downloadImage('https://cdn.example/a/chart.png')).not.toBeNull()
    expect(fetchMock).toHaveBeenCalledTimes(2)
    expect(fetchMock.mock.calls[1][0]).toBe('https://cdn.example/a/charts/2.png')
    // The new target is a new request, so it is resolved and examined afresh.
    expect(h.lookup).toHaveBeenCalledTimes(2)
  })

  it('follows three redirects', async () => {
    for (let i = 0; i < 3; i++) fetchMock.mockImplementationOnce(async () => redirect('/next.png'))

    expect(await downloadImage(IMAGE_URL)).not.toBeNull()
    expect(fetchMock).toHaveBeenCalledTimes(4)
  })

  it('stops after three redirects', async () => {
    fetchMock.mockImplementation(async () => redirect('/next.png'))

    expect(await downloadImage(IMAGE_URL)).toBeNull()
    // One request for the URL and one for each redirect it is allowed.
    expect(fetchMock).toHaveBeenCalledTimes(4)
  })

  it('refuses a redirect with no Location', async () => {
    fetchMock.mockImplementationOnce(
      async () => new Response(null, { status: 301, headers: { location: '' } }),
    )

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses a redirect to a private address', async () => {
    fetchMock.mockImplementationOnce(async () => redirect('http://127.0.0.1:7317/x.png'))

    expect(await downloadImage(IMAGE_URL)).toBeNull()
    expect(fetchMock).toHaveBeenCalledTimes(1)
  })

  it('refuses a redirect to a name that resolves privately', async () => {
    fetchMock.mockImplementationOnce(async () => redirect('https://inside.example/x.png'))
    h.lookup.mockImplementation(async (host: string) =>
      host === 'inside.example'
        ? [{ address: '10.1.1.1', family: 4 }]
        : [{ address: PUBLIC_IP, family: 4 }],
    )

    expect(await downloadImage(IMAGE_URL)).toBeNull()
    expect(fetchMock).toHaveBeenCalledTimes(1)
    expect(h.lookup).toHaveBeenCalledWith('inside.example', { all: true })
  })

  it('refuses a redirect whose Location is not a URL', async () => {
    fetchMock.mockImplementationOnce(async () => redirect('http://['))

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })
})

describe('downloadImage: responses it will not accept', () => {
  it('refuses a content type that is not a raster image', async () => {
    for (const type of ['text/html', 'application/json', 'image/svg+xml', 'image/avif', '']) {
      serve('<html></html>', { 'content-type': type })
      expect(await downloadImage(IMAGE_URL)).toBeNull()
    }
  })

  it('refuses a response with no content type', async () => {
    fetchMock.mockImplementation(async () => new Response(PNG))
    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses bytes that are not a picture, whatever the content type says', async () => {
    serve('<html>Not found</html>', { 'content-type': 'image/png' })

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses a status other than 200', async () => {
    for (const status of [206, 404, 500]) {
      fetchMock.mockImplementation(
        async () => new Response(PNG, { status, headers: { 'content-type': 'image/png' } }),
      )
      expect(await downloadImage(IMAGE_URL)).toBeNull()
    }
  })

  it('refuses an image the Content-Length declares too large', async () => {
    serve(PNG, { 'content-length': String(MAX_IMAGE_BYTES + 1) })

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses an image whose bytes exceed the cap with no Content-Length', async () => {
    serve(Buffer.concat([PNG, Buffer.alloc(MAX_IMAGE_BYTES)]))

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('allows an image exactly at the cap', async () => {
    serve(Buffer.concat([PNG, Buffer.alloc(MAX_IMAGE_BYTES - PNG.byteLength)]), {
      'content-length': String(MAX_IMAGE_BYTES),
    })

    expect((await downloadImage(IMAGE_URL))?.buffer.byteLength).toBe(MAX_IMAGE_BYTES)
  })

  it('refuses a request that fails', async () => {
    fetchMock.mockRejectedValue(new TypeError('fetch failed'))

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })

  it('refuses a body that cannot be read', async () => {
    fetchMock.mockImplementation(
      async () =>
        new Response(
          new ReadableStream({
            start(controller) {
              controller.error(new Error('socket hang up'))
            },
          }),
          { headers: { 'content-type': 'image/png' } },
        ),
    )

    expect(await downloadImage(IMAGE_URL)).toBeNull()
  })
})
