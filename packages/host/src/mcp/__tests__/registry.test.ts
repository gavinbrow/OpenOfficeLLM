// MCP server start/stop races.
//
// Stopping a server while its `start()` is still in flight used to leave the
// in-flight start free to assign its client when it finally resumed — the child
// process was then orphaned: running, holding a port, and invisible to the
// registry. The generation token in registry.ts is what makes the late start a
// no-op; these tests pin that behaviour.

import { describe, it, expect, beforeEach, vi } from 'vitest'
import type { McpServerConfig } from '@openofficellm/shared'

const h = vi.hoisted(() => ({
  instances: [] as FakeClient[],
  configs: [] as McpServerConfig[],
  /** 'gate' leaves start() pending until `resolveStart()` is called. */
  mode: 'auto' as 'auto' | 'gate',
  resolveStart: null as null | (() => void),
  rejectStart: null as null | ((e: Error) => void),
}))

interface FakeClient {
  cfg: McpServerConfig
  closed: boolean
  start(): Promise<void>
  listTools(): Promise<unknown[]>
  close(): Promise<void>
}

vi.mock('../client.js', () => ({
  McpClient: class implements FakeClient {
    closed = false
    constructor(readonly cfg: McpServerConfig) {
      h.instances.push(this)
    }
    start(): Promise<void> {
      if (h.mode === 'gate') {
        return new Promise<void>((resolve, reject) => {
          h.resolveStart = resolve
          h.rejectStart = reject
        })
      }
      return Promise.resolve()
    }
    listTools(): Promise<unknown[]> {
      return Promise.resolve([{ name: 'echo', serverId: this.cfg.id, description: 'echo' }])
    }
    close(): Promise<void> {
      this.closed = true
      return Promise.resolve()
    }
  },
}))

vi.mock('../../config.js', () => ({
  loadConfig: () => ({ settings: { mcpServers: h.configs, mcpToolConsent: {} } }),
}))

vi.mock('../../logging.js', () => ({
  logger: { info: () => {}, warn: () => {}, debug: () => {}, error: () => {} },
}))

import { syncServers, stopAllServers, listServers } from '../registry.js'

function server(): McpServerConfig {
  return {
    id: 'srv',
    name: 'Test server',
    transport: 'stdio',
    command: 'echo',
    enabled: true,
  }
}

describe('mcp registry start/stop race', () => {
  beforeEach(async () => {
    await stopAllServers()
    h.instances.length = 0
    h.resolveStart = null
    h.rejectStart = null
    h.mode = 'auto'
    h.configs = []
  })

  it('starts a server normally', async () => {
    h.configs = [server()]
    await syncServers()
    expect(h.instances).toHaveLength(1)
    expect(listServers()[0].status).toBe('ready')
    expect(h.instances[0].closed).toBe(false)
  })

  it('closes a client whose start finished after the server was stopped', async () => {
    h.configs = [server()]
    h.mode = 'gate'

    const syncing = syncServers()
    await vi.waitFor(() => expect(h.instances).toHaveLength(1))
    const client = h.instances[0]

    // Stop while start() is still pending. The server is disabled in config,
    // which is exactly what the settings UI does when the toggle flips off.
    h.configs = []
    await stopAllServers()

    // Let the orphaned start resume: it must not assign the client, and must
    // close the child it spawned.
    h.resolveStart!()
    await syncing

    expect(client.closed).toBe(true)
    expect(listServers()).toEqual([])
  })

  it('ignores a failure from a cancelled start', async () => {
    h.configs = [server()]
    h.mode = 'gate'

    const syncing = syncServers()
    await vi.waitFor(() => expect(h.instances).toHaveLength(1))
    const client = h.instances[0]

    h.configs = []
    await stopAllServers()
    h.rejectStart!(new Error('boom'))
    await syncing

    expect(client.closed).toBe(true)
    // A cleared registry reports nothing, not a stale 'error' entry.
    expect(listServers()).toEqual([])
  })
})
