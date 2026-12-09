// Snapshot-before-run and the "Revert run" safety net.
//
// One snapshot is live at a time: direct/agentic turns capture before their
// first tool call, propose turns capture when the user accepts their edits, and
// switching/deleting a chat drops it.

import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest'
import { DEFAULT_SETTINGS, type DocumentContext, type StreamEvent } from '@openofficellm/shared'
import { openChatStream } from '../../api/stream'
import type { HostAdapter, SnapshotPayload } from '../../host/adapter'
import { installFakeShell } from '../../test/fakeShell'

vi.mock('../../api/stream', () => ({
  openChatStream: vi.fn(),
}))

import { useChatStore } from '../chatStore'
import { useSettingsStore } from '../settingsStore'
import { useModelsStore } from '../modelsStore'
import { useUiStore } from '../uiStore'
import { useProposalStore } from '../proposalStore'

const openStream = vi.mocked(openChatStream)

function context(): DocumentContext {
  return { host: 'word', scope: 'selection', text: 'Hello', tokenEstimate: 2 }
}

function snapshot(id = 'snap_1'): SnapshotPayload {
  return {
    id,
    host: 'word',
    createdAt: new Date(0).toISOString(),
    sizeBytes: 10,
    data: { kind: 'ooxml', ooxml: '<w:document/>' },
  }
}

function adapter(overrides: Partial<HostAdapter> = {}): HostAdapter {
  return {
    host: 'word',
    getContext: async () => context(),
    search: async () => [],
    ...overrides,
  } as unknown as HostAdapter
}

/** A stream whose events are pushed by the test. */
function makeStream() {
  const queue: StreamEvent[] = []
  let wake: (() => void) | null = null
  let aborted = false
  let closed = false
  const handle = {
    abort: () => {
      aborted = true
      wake?.()
      wake = null
    },
    events: (async function* () {
      for (;;) {
        if (queue.length > 0) {
          yield queue.shift()!
          continue
        }
        if (aborted || closed) return
        await new Promise<void>((resolve) => {
          wake = resolve
        })
      }
    })(),
  }
  return {
    handle,
    push: (ev: StreamEvent) => {
      queue.push(ev)
      wake?.()
      wake = null
    },
    close: () => {
      closed = true
      wake?.()
      wake = null
    },
  }
}

beforeEach(() => {
  window.localStorage.clear()
  useChatStore.setState({
    conversations: [],
    activeId: null,
    streaming: false,
    streamingRequestId: null,
    runningTool: null,
    lastError: null,
    reconnecting: null,
    stepLimit: null,
    runSnapshot: null,
  })
  useSettingsStore.setState({ settings: { ...DEFAULT_SETTINGS } })
  useModelsStore.setState({ selectedModelId: 'test/model' })
  useUiStore.setState({ toasts: [] })
  useProposalStore.setState({ proposals: [], lastResult: null, applying: false })
  openStream.mockReset()
})

afterEach(() => {
  vi.restoreAllMocks()
})

describe('snapshot capture', () => {
  it.each(['direct', 'agentic'] as const)('captures the document before a %s run', async (mode) => {
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)
    const snap = snapshot()
    const snapFn = vi.fn(async () => snap)
    installFakeShell({ host: 'word', adapter: adapter({ snapshot: snapFn }) })

    const sending = useChatStore.getState().send('change it', { mode })
    await vi.waitFor(() => expect(openStream).toHaveBeenCalled())

    expect(snapFn).toHaveBeenCalledTimes(1)
    const run = useChatStore.getState().runSnapshot
    expect(run?.snapshot).toBe(snap)
    expect(run?.conversationId).toBe(useChatStore.getState().activeId)
    expect(run?.changed).toBe(false)

    stream.push({ type: 'done', requestId: 'r1' })
    await sending
  })

  it('does not capture during a propose turn (nothing is applied yet)', async () => {
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)
    const snapFn = vi.fn(async () => snapshot())
    installFakeShell({ host: 'word', adapter: adapter({ snapshot: snapFn }) })

    const sending = useChatStore.getState().send('change it', { mode: 'propose' })
    await vi.waitFor(() => expect(openStream).toHaveBeenCalled())
    expect(snapFn).not.toHaveBeenCalled()

    stream.push({ type: 'done', requestId: 'r1' })
    await sending
    expect(useChatStore.getState().runSnapshot).toBeNull()
  })

  it('marks the snapshot as changed once a write tool lands', async () => {
    const first = makeStream()
    const second = makeStream()
    openStream.mockReturnValueOnce(first.handle).mockReturnValueOnce(second.handle)
    const snap = snapshot()
    installFakeShell({
      host: 'word',
      adapter: adapter({ snapshot: vi.fn(async () => snap) }),
      writeTools: ['insert_text'],
    })

    const sending = useChatStore.getState().send('write', { mode: 'direct' })
    await vi.waitFor(() => expect(openStream).toHaveBeenCalledTimes(1))
    first.push({ type: 'start', requestId: 'r1', model: 'test/model' })
    first.push({ type: 'tool_call', toolCall: { id: 't1', name: 'insert_text', arguments: '{}' } })
    first.push({ type: 'done', requestId: 'r1' })

    await vi.waitFor(() => expect(useChatStore.getState().runSnapshot?.changed).toBe(true))
    await vi.waitFor(() => expect(openStream).toHaveBeenCalledTimes(2))
    second.push({ type: 'done', requestId: 'r2' })
    await sending

    expect(useChatStore.getState().runSnapshot?.snapshot).toBe(snap)
  })

  it('replaces the previous snapshot when a new turn starts', async () => {
    const first = makeStream()
    openStream.mockReturnValue(first.handle)
    const firstSnap = snapshot('snap_1')
    installFakeShell({
      host: 'word',
      adapter: adapter({ snapshot: vi.fn(async () => firstSnap) }),
    })

    const sending = useChatStore.getState().send('one', { mode: 'direct' })
    await vi.waitFor(() => expect(useChatStore.getState().runSnapshot).not.toBeNull())
    first.push({ type: 'done', requestId: 'r1' })
    await sending

    const second = makeStream()
    openStream.mockReturnValue(second.handle)
    const secondSnap = snapshot('snap_2')
    installFakeShell({
      host: 'word',
      adapter: adapter({ snapshot: vi.fn(async () => secondSnap) }),
    })

    const resending = useChatStore.getState().send('two', { mode: 'direct' })
    await vi.waitFor(() => expect(useChatStore.getState().runSnapshot?.snapshot.id).toBe('snap_2'))
    second.push({ type: 'done', requestId: 'r2' })
    await resending
  })
})

describe('snapshot lifecycle', () => {
  function seedSnapshot() {
    useChatStore.getState().recordRunSnapshot(snapshot(), 'c1', true)
    useChatStore.setState({
      conversations: [
        { id: 'c1', title: 'C1', messages: [], createdAt: 1, updatedAt: 1 },
        { id: 'c2', title: 'C2', messages: [], createdAt: 2, updatedAt: 2 },
      ],
      activeId: 'c1',
    })
  }

  it('clears on a chat switch', () => {
    installFakeShell({ host: 'word' })
    seedSnapshot()
    useChatStore.getState().selectChat('c2')
    expect(useChatStore.getState().runSnapshot).toBeNull()
  })

  it('clears when the owning chat is deleted', () => {
    installFakeShell({ host: 'word' })
    seedSnapshot()
    useChatStore.getState().deleteChat('c1')
    expect(useChatStore.getState().runSnapshot).toBeNull()
  })

  it('survives selecting the chat already active', () => {
    installFakeShell({ host: 'word' })
    seedSnapshot()
    useChatStore.getState().selectChat('c1')
    expect(useChatStore.getState().runSnapshot).not.toBeNull()
  })
})

describe('revertRun', () => {
  it('restores the snapshot, clears it, and reports success', async () => {
    const snap = snapshot()
    const restore = vi.fn(async () => undefined)
    installFakeShell({ host: 'word', adapter: adapter({ restore }) })
    useChatStore.getState().recordRunSnapshot(snap, 'c1', true)

    await useChatStore.getState().revertRun()

    expect(restore).toHaveBeenCalledWith(snap)
    expect(useChatStore.getState().runSnapshot).toBeNull()
    expect(useUiStore.getState().toasts.at(-1)).toMatchObject({ kind: 'success' })
  })

  it('reports a restore failure and still clears the snapshot', async () => {
    const restore = vi.fn(async () => {
      throw new Error('too large to snapshot')
    })
    installFakeShell({ host: 'word', adapter: adapter({ restore }) })
    useChatStore.getState().recordRunSnapshot(snapshot(), 'c1', true)

    await useChatStore.getState().revertRun()

    expect(useChatStore.getState().runSnapshot).toBeNull()
    const toast = useUiStore.getState().toasts.at(-1)
    expect(toast).toMatchObject({ kind: 'error' })
    expect(toast?.message).toMatch(/too large to snapshot/i)
  })

  it('explains when no document adapter is available', async () => {
    installFakeShell({ host: 'word', adapter: null })
    useChatStore.getState().recordRunSnapshot(snapshot(), 'c1', true)

    await useChatStore.getState().revertRun()

    expect(useChatStore.getState().runSnapshot).toBeNull()
    expect(useUiStore.getState().toasts.at(-1)).toMatchObject({ kind: 'error' })
  })
})

describe('proposal applies', () => {
  it('snapshots before applying staged edits so the batch is revertible', async () => {
    const snap = snapshot()
    const snapFn = vi.fn(async () => snap)
    installFakeShell({
      host: 'word',
      adapter: adapter({
        snapshot: snapFn,
        applyEdits: vi.fn(async () => ({ ok: true, summary: 'Applied.' })),
      }),
    })
    useChatStore.setState({ activeId: 'c1' })
    useProposalStore.setState({
      proposals: [
        {
          id: 'p1',
          description: 'replace',
          edit: { kind: 'replaceAll', text: 'x' } as never,
          turnId: '1',
        },
      ],
      lastResult: null,
      applying: false,
    })

    await useProposalStore.getState().applyAll()

    expect(snapFn).toHaveBeenCalledTimes(1)
    expect(useChatStore.getState().runSnapshot).toMatchObject({
      conversationId: 'c1',
      snapshot: snap,
      changed: true,
    })
  })
})
