// Spawning stdio MCP servers on Windows.
//
// A stdio server is spawned through a shell, because without one every .cmd
// shim on Windows fails with ENOENT — and under a shell Node joins the
// command and the args with bare spaces and leaves the quoting to the caller.
// A python under `C:\Users\<name with a space>\AppData\...`, or an allowed
// directory under the same profile, was therefore cut in two and the server
// exited with code 1. These tests pin the quoting that keeps each piece whole,
// and that a server configured without spaces — and every server off Windows —
// is spawned exactly as before.
//
// spawn is replaced by a fake that answers JSON-RPC over the pipes the client
// opens, and the platform is forced per test, so no process is started and
// every test passes on every platform.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'
import { EventEmitter } from 'node:events'
import type { ChildProcessWithoutNullStreams } from 'node:child_process'
import type { McpServerConfig } from '@openofficellm/shared'

const h = vi.hoisted(() => ({ spawn: vi.fn() }))

vi.mock('node:child_process', async (importOriginal) => ({
  ...(await importOriginal<typeof import('node:child_process')>()),
  spawn: h.spawn,
}))

vi.mock('../../logging.js', () => ({
  logger: { info: () => {}, warn: () => {}, debug: () => {}, error: () => {} },
}))

import { McpClient, quoteWindowsShellArg } from '../client.js'

const PYTHON = 'C:\\Users\\Gavin Brown\\AppData\\Local\\Programs\\Python\\Python312\\python.exe'
const DOCS = 'C:\\Users\\Gavin Brown\\Documents\\OpenOfficeLLM'

/** How process.platform is really defined, so each test can put it back. */
const platformDescriptor = Object.getOwnPropertyDescriptor(process, 'platform')!

/** What the fake server answers each request with. */
const REPLIES: Record<string, unknown> = {
  initialize: {
    protocolVersion: '2024-11-05',
    capabilities: {},
    serverInfo: { name: 'fake', version: '0' },
  },
  'tools/list': {
    tools: [{ name: 'echo', description: 'Echoes its arguments', inputSchema: { type: 'object' } }],
  },
}

/** A pipe that takes no notice of encoding and hands whatever is written to
 *  it to a callback instead of to a process. */
class FakePipe extends EventEmitter {
  constructor(private readonly onWrite: (chunk: string) => void) {
    super()
  }

  setEncoding(): void {}

  write(chunk: string, done?: () => void): boolean {
    this.onWrite(chunk)
    done?.()
    return true
  }
}

/** A stand-in for the spawned server: a JSON-RPC endpoint wired straight to
 *  the client's pipes. A request is answered on the next turn, the way a real
 *  reply arrives; a notification gets nothing back. */
function fakeServer(): ChildProcessWithoutNullStreams {
  const stdout = new FakePipe(() => {})
  const stderr = new FakePipe(() => {})
  const child = new EventEmitter() as unknown as ChildProcessWithoutNullStreams
  const stdin = new FakePipe((chunk) => {
    for (const line of chunk.split('\n')) {
      if (!line) continue
      const msg = JSON.parse(line) as { id?: number; method: string }
      if (msg.id === undefined) continue // a notification from the client
      const result = REPLIES[msg.method] ?? {}
      const reply = JSON.stringify({ jsonrpc: '2.0', id: msg.id, result })
      setImmediate(() => stdout.emit('data', `${reply}\n`))
    }
  })
  return Object.assign(child, {
    stdin,
    stdout,
    stderr,
    kill: () => {
      setImmediate(() => child.emit('exit', 0, null))
      return true
    },
  })
}

/** Make the code under test see this platform until the test ends. */
function setPlatform(platform: NodeJS.Platform): void {
  Object.defineProperty(process, 'platform', {
    value: platform,
    enumerable: true,
    configurable: true,
  })
}

function stdio(command: string, args: string[]): McpServerConfig {
  return { id: 'files', name: 'Files', transport: 'stdio', command, args, enabled: true }
}

/** Start a server through the client, list its tools, stop it, and return
 *  what spawn was given. */
async function startServer(cfg: McpServerConfig) {
  const client = new McpClient(cfg)
  await client.start()
  expect((await client.listTools()).map((t) => t.name)).toEqual(['echo'])
  await client.close()

  expect(h.spawn).toHaveBeenCalledTimes(1)
  const [command, args, options] = h.spawn.mock.calls[0]
  return {
    command,
    args,
    shell: options.shell,
    /** The line Node builds out of the command and the args for cmd.exe. */
    line: [command, ...args].join(' '),
  }
}

beforeEach(() => {
  h.spawn.mockReset()
  h.spawn.mockImplementation(fakeServer)
})

afterEach(() => {
  Object.defineProperty(process, 'platform', platformDescriptor)
})

describe('quoteWindowsShellArg', () => {
  it('leaves a value with no whitespace or quotes as it is', () => {
    for (const value of [
      'npx',
      '-y',
      '@antv/mcp-server-chart',
      'C:\\Windows\\System32\\cmd.exe',
      '--root=C:\\tools',
    ]) {
      expect(quoteWindowsShellArg(value)).toBe(value)
    }
  })

  it('wraps a value with whitespace in double quotes', () => {
    expect(quoteWindowsShellArg(DOCS)).toBe(`"${DOCS}"`)
    expect(quoteWindowsShellArg(PYTHON)).toBe(`"${PYTHON}"`)
    expect(quoteWindowsShellArg('one\ttwo')).toBe('"one\ttwo"')
  })

  it('escapes a double quote inside the value', () => {
    expect(quoteWindowsShellArg('say "hello"')).toBe('"say \\"hello\\""')
    expect(quoteWindowsShellArg('a"b')).toBe('"a\\"b"')
    // A lone quote is not a value already wrapped in quotes.
    expect(quoteWindowsShellArg('"')).toBe('"\\""')
  })

  it('leaves a value that is already wrapped in double quotes alone', () => {
    for (const value of [`"${DOCS}"`, '"C:\\Program Files\\nodejs\\npx.cmd"', '""']) {
      expect(quoteWindowsShellArg(value)).toBe(value)
    }
  })

  it('quotes an empty value', () => {
    expect(quoteWindowsShellArg('')).toBe('""')
  })

  it('quotes the directories of an allowed-directories list that need it', () => {
    const dirs = [DOCS, 'C:\\scratch', 'C:\\Users\\Gavin Brown\\OneDrive - Work']

    expect(dirs.map(quoteWindowsShellArg)).toEqual([
      `"${DOCS}"`,
      'C:\\scratch',
      '"C:\\Users\\Gavin Brown\\OneDrive - Work"',
    ])
  })

  it('quotes an option whose value contains a space', () => {
    expect(quoteWindowsShellArg(`--directory=${DOCS}`)).toBe(`"--directory=${DOCS}"`)
  })
})

describe('stdio spawn', () => {
  it('quotes a command and args with spaces before they reach the shell on Windows', async () => {
    setPlatform('win32')

    const { command, args, shell, line } = await startServer(stdio(PYTHON, ['-m', 'server', DOCS]))

    expect(shell).toBe(true)
    expect(command).toBe(`"${PYTHON}"`)
    expect(args).toEqual(['-m', 'server', `"${DOCS}"`])
    expect(line).toBe(`"${PYTHON}" -m server "${DOCS}"`)
  })

  it('spawns a command without spaces on Windows exactly as before', async () => {
    setPlatform('win32')

    const { command, args, shell, line } = await startServer(
      stdio('npx', ['-y', '@antv/mcp-server-chart']),
    )

    expect(shell).toBe(true)
    expect(command).toBe('npx')
    expect(args).toEqual(['-y', '@antv/mcp-server-chart'])
    expect(line).toBe('npx -y @antv/mcp-server-chart')
  })

  it('passes the command and the args through untouched off Windows', async () => {
    const args = ['-m', 'server', DOCS]

    for (const platform of ['darwin', 'linux'] as const) {
      setPlatform(platform)
      h.spawn.mockClear()

      const given = await startServer(stdio(PYTHON, args))

      expect(given.shell).toBe(false)
      expect(given.command).toBe(PYTHON)
      // The very array from the config, strings and all.
      expect(given.args).toBe(args)
    }
  })
})
