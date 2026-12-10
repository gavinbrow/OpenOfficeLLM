// Image download for MCP tool results.
//
// A chart server often answers a tool call with nothing but the address of the
// picture it has just drawn. For that picture to reach the model the host has
// to fetch it — and the host would be fetching whatever address a tool (or a
// prompt injection hiding inside one) cares to name, from the user's machine,
// over the user's network. Unchecked, that is a way to probe the intranet, a
// cloud metadata endpoint, or this host's own port.
//
// So nothing is requested until the whole URL has been examined: http(s) only,
// no embedded credentials, and a name that resolves exclusively to public
// addresses. Redirects are followed by hand so that every hop gets the same
// examination — a public address that bounces to 127.0.0.1 is still a request
// to 127.0.0.1.

import dns from 'node:dns'
import { BlockList, isIP } from 'node:net'

/** Redirects followed after the first request. Four requests in all is
 *  generous for a CDN and too few for a redirect chain to be useful cover. */
const MAX_REDIRECTS = 3
const TIMEOUT_MS = 15_000

/** Cap on one picture, whether it arrives as an image part or is fetched from
 *  a URL. The client applies the same number to both. */
export const MAX_IMAGE_BYTES = 20 * 1024 * 1024

/** The raster types vision models accept, as a gate on what the server says it
 *  is sending. Anything else — an HTML error page served with a 200, an SVG, a
 *  document — is not a picture to show the model. What the bytes really are
 *  is decided by `sniffImageMime` once they have been read. */
const IMAGE_TYPES = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp'])

/** The bytes each type of picture opens with. WebP is not among them: its
 *  signature is split in two by the file size. */
const SIGNATURES: ReadonlyArray<readonly [Buffer, string]> = [
  [Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), 'image/png'],
  [Buffer.from([0xff, 0xd8, 0xff]), 'image/jpeg'],
  [Buffer.from('GIF87a', 'latin1'), 'image/gif'],
  [Buffer.from('GIF89a', 'latin1'), 'image/gif'],
]

const REDIRECT_STATUSES = new Set([301, 302, 303, 307, 308])

const PRIVATE_V4 = [
  ['0.0.0.0', 8], // "This" network. 0.0.0.0 reaches the local machine.
  ['10.0.0.0', 8], // Private.
  ['100.64.0.0', 10], // Carrier-grade NAT.
  ['127.0.0.0', 8], // Loopback.
  ['169.254.0.0', 16], // Link-local, which includes cloud metadata endpoints.
  ['172.16.0.0', 12], // Private.
  ['192.168.0.0', 16], // Private.
  ['224.0.0.0', 4], // Multicast.
  ['240.0.0.0', 4], // Reserved, including the broadcast address.
] as const

const PRIVATE_V6 = [
  ['::', 96], // Unspecified, loopback, and the deprecated IPv4-compatible form.
  ['fe80::', 10], // Link-local.
  ['fc00::', 7], // Unique local.
  ['ff00::', 8], // Multicast.
] as const

const PRIVATE = new BlockList()
for (const [network, bits] of PRIVATE_V4) PRIVATE.addSubnet(network, bits, 'ipv4')
for (const [network, bits] of PRIVATE_V6) PRIVATE.addSubnet(network, bits, 'ipv6')

/** Names that exist only on the local machine or its own network. They are
 *  refused before any lookup: what a resolver happens to answer for them is
 *  not the point. */
const PRIVATE_HOSTNAMES = ['localhost', '.localhost', '.local', '.internal']

/** True when an address is one a public host could have. Anything that is not
 *  an IP address at all is refused as well — this code cannot vouch for a form
 *  it does not recognise. An IPv4-mapped IPv6 address is measured against the
 *  IPv4 rules too, so `::ffff:127.0.0.1` cannot stand in for 127.0.0.1. */
function isPublicAddress(address: string): boolean {
  const family = isIP(address)
  return family !== 0 && !PRIVATE.check(address, family === 6 ? 'ipv6' : 'ipv4')
}

async function hasPublicHost(hostname: string): Promise<boolean> {
  // The URL parser keeps the brackets on an IPv6 literal, and a fully
  // qualified name may end in a dot.
  const host = (hostname.startsWith('[') ? hostname.slice(1, -1) : hostname).replace(/\.$/, '')
  if (PRIVATE_HOSTNAMES.some((suffix) => host === suffix || host.endsWith(suffix))) {
    return false
  }
  if (isIP(host)) return isPublicAddress(host)
  let addresses: dns.LookupAddress[]
  try {
    addresses = await dns.promises.lookup(host, { all: true })
  } catch {
    // No such name, or no resolver to ask. Nothing to vouch for.
    return false
  }
  return addresses.length > 0 && addresses.every((a) => isPublicAddress(a.address))
}

/** Let go of a response that will not be read, so the connection is released
 *  instead of being held until the body is garbage-collected. */
function discard(res: Response): void {
  res.body?.cancel().catch(() => undefined)
}

/** The type of a picture, read from its first bytes: PNG, JPEG, GIF or WebP,
 *  or null for anything else.
 *
 *  A content type is the server's claim, and a claim can be wrong — the AntV
 *  chart server serves a PNG under `image/jpeg`. A provider that checks the
 *  media type against the bytes refuses such a picture, so the type a picture
 *  is stored under comes from here wherever the bytes can be recognised. */
export function sniffImageMime(buf: Buffer): string | null {
  for (const [signature, mimeType] of SIGNATURES) {
    if (buf.subarray(0, signature.length).equals(signature)) return mimeType
  }
  // RIFF....WEBP: four bytes of container, four of file size, then the type.
  if (
    buf.subarray(0, 4).toString('latin1') === 'RIFF' &&
    buf.subarray(8, 12).toString('latin1') === 'WEBP'
  ) {
    return 'image/webp'
  }
  return null
}

/**
 * Fetch an image from a URL that came out of a tool result.
 *
 * Never throws: a server that is down, slow, or answering with something that
 * is not a raster image yields `null`, and the caller leaves the URL in the
 * tool's text for the model to read. The type returned is read from the bytes
 * themselves: a content type is only the server's claim.
 */
export async function downloadImage(
  url: string,
): Promise<{ buffer: Buffer; mimeType: string } | null> {
  try {
    let target = new URL(url)
    // One iteration for the request itself, then one per allowed redirect.
    for (let redirects = 0; redirects <= MAX_REDIRECTS; redirects++) {
      if (target.protocol !== 'http:' && target.protocol !== 'https:') return null
      // `http://host@127.0.0.1/` and its relatives read one way to a human and
      // another to a parser. A URL with credentials in it is never wanted.
      if (target.username || target.password) return null
      if (!(await hasPublicHost(target.hostname))) return null

      const res = await fetch(target.href, {
        redirect: 'manual',
        signal: AbortSignal.timeout(TIMEOUT_MS),
      })

      if (REDIRECT_STATUSES.has(res.status)) {
        const location = res.headers.get('location')
        discard(res)
        // Resolved against the current URL, as a browser would, and the next
        // iteration examines the new target before anything is sent to it.
        if (!location) return null
        target = new URL(location, target)
        continue
      }
      if (res.status !== 200) {
        discard(res)
        return null
      }

      const contentType = (res.headers.get('content-type') ?? '').split(';')[0].trim().toLowerCase()
      if (!IMAGE_TYPES.has(contentType)) {
        discard(res)
        return null
      }
      // A missing or malformed header parses to 0 or NaN, and neither is over
      // the cap. It is the server's own claim, so the bytes are counted too.
      const declared = Number(res.headers.get('content-length'))
      if (declared > MAX_IMAGE_BYTES) {
        discard(res)
        return null
      }
      const buffer = Buffer.from(await res.arrayBuffer())
      if (buffer.byteLength > MAX_IMAGE_BYTES) return null
      // The header only vouched for the kind of file worth reading. The type
      // stored is the one the bytes have, and bytes that are not a picture at
      // all are refused, whatever the server called them.
      const mimeType = sniffImageMime(buffer)
      return mimeType ? { buffer, mimeType } : null
    }
    return null
  } catch {
    return null
  }
}
