// Attachment byte fetch: the step that turns an attachment id into picture
// data for add_image.
//
// It has to present the bearer token, because the host answers 401 without
// it, while leaving Content-Type alone, because a GET has no body to describe.

import { describe, it, expect, vi, afterEach } from 'vitest'
import { configureApi, getAttachmentBytes } from '../client'

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47])
const fetchMock = vi.fn()

function stubFetch(response: () => Response) {
  fetchMock.mockReset()
  fetchMock.mockImplementation(async () => response())
  vi.stubGlobal('fetch', fetchMock)
}

function requestHeaders(): Record<string, string> {
  return fetchMock.mock.calls[0][1].headers
}

afterEach(() => {
  vi.unstubAllGlobals()
  configureApi({ baseUrl: '', token: '' })
})

describe('getAttachmentBytes', () => {
  it('fetches the bytes with the bearer token and no content type', async () => {
    configureApi({ baseUrl: 'https://127.0.0.1:7317', token: 'secret' })
    stubFetch(() => new Response(PNG, { headers: { 'content-type': 'image/png' } }))

    const image = await getAttachmentBytes('att-1')

    expect(Array.from(new Uint8Array(image.buffer))).toEqual(Array.from(PNG))
    expect(image.mimeType).toBe('image/png')
    expect(fetchMock).toHaveBeenCalledTimes(1)
    expect(fetchMock.mock.calls[0][0]).toBe('https://127.0.0.1:7317/api/attachments/att-1')
    expect(requestHeaders()).toEqual({ Authorization: 'Bearer secret' })
  })

  it('sends no Authorization header when there is no token', async () => {
    configureApi({ token: '' })
    stubFetch(() => new Response(PNG))

    await getAttachmentBytes('att-1')

    expect(requestHeaders()).toEqual({})
  })

  it('names the attachment id only as a path segment', async () => {
    stubFetch(() => new Response(PNG))

    await getAttachmentBytes('a/../b?x=1')

    expect(fetchMock.mock.calls[0][0]).toBe('/api/attachments/a%2F..%2Fb%3Fx%3D1')
  })

  it('falls back to octet-stream when the host names no type', async () => {
    stubFetch(() => new Response(PNG))

    expect((await getAttachmentBytes('att-1')).mimeType).toBe('application/octet-stream')
  })

  it('throws the host’s error when the attachment is gone', async () => {
    stubFetch(
      () =>
        new Response(JSON.stringify({ code: 'not_found', message: 'attachment not found' }), {
          status: 404,
          headers: { 'content-type': 'application/json' },
        }),
    )

    await expect(getAttachmentBytes('att-gone')).rejects.toMatchObject({
      code: 'not_found',
      message: 'attachment not found',
    })
  })

  it('reports a failed connection as a retryable network error', async () => {
    fetchMock.mockReset()
    fetchMock.mockRejectedValue(new TypeError('fetch failed'))
    vi.stubGlobal('fetch', fetchMock)

    await expect(getAttachmentBytes('att-1')).rejects.toMatchObject({
      code: 'network',
      message: 'fetch failed',
      retryable: true,
    })
  })
})
