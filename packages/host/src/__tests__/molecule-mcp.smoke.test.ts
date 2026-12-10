import { describe, it, expect, afterEach } from 'vitest'
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const SMOKE = process.env.MOLECULE_MCP_SMOKE === '1'
const PYTHON = process.env.MOLECULE_MCP_PYTHON ?? 'python'
const TIMEOUT_MS = 60_000
const ASPIRIN = 'CC(=O)Oc1ccccc1C(=O)O'
const PROTOCOL_VERSION = '2024-11-05'

const here = path.dirname(fileURLToPath(import.meta.url))
const serverPath = path.resolve(
  here,
  '..',
  '..',
  '..',
  '..',
  'mcp-servers',
  'molecule-draw',
  'server.py',
)

interface JsonRpcResponse {
  jsonrpc: '2.0'
  id?: number
  result?: unknown
  error?: { code: number; message: string }
}

interface ContentPart {
  type: string
  text?: string
  data?: string
  mimeType?: string
}

interface ToolResult {
  content: ContentPart[]
  isError?: boolean
}

interface Pending {
  resolve: (value: unknown) => void
  reject: (err: Error) => void
  timer: NodeJS.Timeout
}

const live = new Set<MoleculeServer>()

class MoleculeServer {
  serverName: string | undefined
  private child: ChildProcessWithoutNullStreams
  private nextId = 1
  private buffer = ''
  private stderr = ''
  private pending = new Map<number, Pending>()

  private constructor() {
    this.child = spawn(PYTHON, [serverPath], { stdio: 'pipe' })
    live.add(this)
    this.child.stdout.setEncoding('utf8')
    this.child.stdout.on('data', (chunk: string) => this.onData(chunk))
    this.child.stderr.setEncoding('utf8')
    this.child.stderr.on('data', (chunk: string) => {
      this.stderr = (this.stderr + chunk).slice(-2000)
    })
    this.child.on('error', (err) => this.failAll(err))
    this.child.on('exit', (code, signal) => {
      const status = `code ${code ?? 'null'}, signal ${signal ?? 'none'}`
      this.failAll(new Error(`molecule-draw exited (${status}). stderr: ${this.stderr}`))
    })
  }

  static async start(): Promise<MoleculeServer> {
    const server = new MoleculeServer()
    await server.initialize()
    return server
  }

  private async initialize(): Promise<void> {
    const result = (await this.request('initialize', {
      protocolVersion: PROTOCOL_VERSION,
      capabilities: {},
      clientInfo: { name: 'OpenOfficeLLM smoke test', version: '0' },
    })) as { serverInfo?: { name?: string } } | undefined
    this.serverName = result?.serverInfo?.name
    this.notify('notifications/initialized')
  }

  async listTools(): Promise<string[]> {
    const result = (await this.request('tools/list')) as { tools?: Array<{ name?: string }> }
    return (result?.tools ?? []).map((tool) => tool.name ?? '')
  }

  callTool(args: Record<string, unknown>): Promise<ToolResult> {
    return this.request('tools/call', {
      name: 'draw_molecule',
      arguments: args,
    }) as Promise<ToolResult>
  }

  async stop(): Promise<void> {
    try {
      const child = this.child
      for (const [, entry] of this.pending) clearTimeout(entry.timer)
      this.pending.clear()
      if (child.exitCode !== null) return
      child.kill()
      await new Promise<void>((resolve) => {
        const timer = setTimeout(() => {
          child.kill('SIGKILL')
          resolve()
        }, 5_000)
        child.once('exit', () => {
          clearTimeout(timer)
          resolve()
        })
      })
    } finally {
      live.delete(this)
    }
  }

  private notify(method: string): void {
    this.child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', method })}\n`)
  }

  private request(method: string, params?: unknown): Promise<unknown> {
    const id = this.nextId++
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id)
        reject(new Error(`MCP request timed out: ${method}. stderr: ${this.stderr}`))
      }, TIMEOUT_MS)
      this.pending.set(id, { resolve, reject, timer })
      this.child.stdin.write(
        `${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`,
        (err) => {
          if (!err) return
          clearTimeout(timer)
          this.pending.delete(id)
          reject(err)
        },
      )
    })
  }

  private onData(chunk: string): void {
    this.buffer += chunk
    for (;;) {
      const nl = this.buffer.indexOf('\n')
      if (nl === -1) return
      const line = this.buffer.slice(0, nl).trim()
      this.buffer = this.buffer.slice(nl + 1)
      if (!line) continue
      let msg: JsonRpcResponse
      try {
        msg = JSON.parse(line) as JsonRpcResponse
      } catch {
        this.failAll(new Error(`non-JSON line on molecule-draw stdout: ${line.slice(0, 200)}`))
        continue
      }
      if (msg.id === undefined) continue
      const entry = this.pending.get(msg.id)
      if (!entry) continue
      clearTimeout(entry.timer)
      this.pending.delete(msg.id)
      if (msg.error) entry.reject(new Error(msg.error.message || 'MCP error'))
      else entry.resolve(msg.result)
    }
  }

  private failAll(err: Error): void {
    for (const [, entry] of this.pending) {
      clearTimeout(entry.timer)
      entry.reject(err)
    }
    this.pending.clear()
  }
}

function textOf(result: ToolResult): string {
  return result.content
    .filter((part) => part.type === 'text')
    .map((part) => part.text ?? '')
    .join('\n')
}

afterEach(async () => {
  await Promise.all([...live].map((server) => server.stop()))
}, TIMEOUT_MS)

describe.skipIf(!SMOKE)('molecule-draw smoke (live)', () => {
  it(
    'handshakes over stdio and lists draw_molecule',
    async () => {
      const server = await MoleculeServer.start()
      expect(server.serverName).toBe('molecule-draw')
      expect(await server.listTools()).toContain('draw_molecule')
    },
    TIMEOUT_MS,
  )

  it(
    'renders aspirin as a PNG and reports its formula',
    async () => {
      const server = await MoleculeServer.start()
      const result = await server.callTool({ smiles: ASPIRIN })
      expect(result.isError).toBeFalsy()

      const image = result.content.find((part) => part.type === 'image')
      expect(image?.mimeType).toBe('image/png')
      const bytes = Buffer.from(image?.data ?? '', 'base64')
      expect([...bytes.subarray(0, 4)]).toEqual([0x89, 0x50, 0x4e, 0x47])

      expect(textOf(result)).toContain('C9H8O4')
    },
    TIMEOUT_MS,
  )

  it(
    'returns isError for an invalid SMILES',
    async () => {
      const server = await MoleculeServer.start()
      const result = await server.callTool({ smiles: 'this is not a molecule' })
      expect(result.isError).toBe(true)
      expect(textOf(result)).toContain('Invalid SMILES')
    },
    TIMEOUT_MS,
  )
})
