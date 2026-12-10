// Chat-loop robustness: abort on chat switch, the double-send guard, and
// debounced persistence.
//
// These all live in module-level state (the stream generation counter, the
// persist timer), so each test drives the real store rather than a mock and
// resets the store explicitly between cases.

import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest'
import {
  DEFAULT_SETTINGS,
  type AttachmentRef,
  type ChatMessage,
  type DocumentContext,
  type StreamEvent,
  type ToolCall,
} from '@openofficellm/shared'
import { openChatStream } from '../../api/stream'
import type { HostAdapter } from '../../host/adapter'
import type { ToolOutcome } from '../../host/bridge'
import { installFakeShell } from '../../test/fakeShell'

vi.mock('../../api/stream', () => ({
  openChatStream: vi.fn(),
}))

// Only callMcpTool is replaced. The rest of the client stays real, so the
// other stores the chat loop imports behave as they do in every other test.
vi.mock('../../api/client', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../api/client')>()
  return { ...actual, callMcpTool: vi.fn() }
})

import { useChatStore, pruneConversations } from '../chatStore'
import { callMcpTool } from '../../api/client'
import { useSettingsStore } from '../settingsStore'
import { useModelsStore } from '../modelsStore'
import { useUiStore } from '../uiStore'
import { useProposalStore } from '../proposalStore'
import type { Conversation } from '../chatStore'

const openStream = vi.mocked(openChatStream)
const mcpCall = vi.mocked(callMcpTool)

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
    get aborted() {
      return aborted
    },
  }
}

function context(): DocumentContext {
  return { host: 'word', scope: 'selection', text: 'Hello', tokenEstimate: 2 }
}

function storeMessages(conversationId: string) {
  return useChatStore.getState().conversations.find((c) => c.id === conversationId)?.messages ?? []
}

async function tick(): Promise<void> {
  await Promise.resolve()
  await Promise.resolve()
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
  })
  useSettingsStore.setState({ settings: { ...DEFAULT_SETTINGS } })
  useModelsStore.setState({ selectedModelId: 'test/model' })
  useUiStore.setState({ toasts: [] })
  useProposalStore.setState({ proposals: [], lastResult: null, applying: false })
  openStream.mockReset()
  mcpCall.mockReset()
})

afterEach(() => {
  vi.useRealTimers()
  vi.restoreAllMocks()
})

describe('aborting a turn when the chat changes', () => {
  it('selectChat stops the stream and resets streaming state', async () => {
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)
    installFakeShell({
      host: 'word',
      adapter: { host: 'word', getContext: async () => context() } as unknown as HostAdapter,
    })

    const sending = useChatStore.getState().send('hello')
    await vi.waitFor(() => expect(useChatStore.getState().streaming).toBe(true))
    // streaming is claimed synchronously, before gatherContext; wait for the
    // round to actually open a stream so there is an active handle to abort.
    await vi.waitFor(() => expect(openStream).toHaveBeenCalled())
    const convId = useChatStore.getState().activeId!

    useChatStore.setState((s) => ({
      conversations: [
        ...s.conversations,
        {
          id: 'other',
          title: 'Other',
          messages: [],
          createdAt: 1,
          updatedAt: 1,
          docKey: 'doc:test',
        } satisfies Conversation,
      ],
    }))

    useChatStore.getState().selectChat('other')

    expect(useChatStore.getState().streaming).toBe(false)
    expect(useChatStore.getState().activeId).toBe('other')
    expect(stream.aborted).toBe(true)

    // A late delta must not land in the abandoned transcript.
    stream.push({ type: 'delta', text: 'late' })
    stream.close()
    await sending
    const assistant = storeMessages(convId).find((m) => m.role === 'assistant')
    expect(assistant?.content ?? '').toBe('')
  })

  it('deleteChat stops the stream when the streaming chat is deleted', async () => {
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)
    installFakeShell({
      host: 'word',
      adapter: { host: 'word', getContext: async () => context() } as unknown as HostAdapter,
    })

    const sending = useChatStore.getState().send('hello')
    await vi.waitFor(() => expect(useChatStore.getState().streaming).toBe(true))
    await vi.waitFor(() => expect(openStream).toHaveBeenCalled())
    const convId = useChatStore.getState().activeId!

    useChatStore.getState().deleteChat(convId)

    expect(useChatStore.getState().streaming).toBe(false)
    expect(useChatStore.getState().activeId).toBeNull()
    expect(stream.aborted).toBe(true)

    stream.close()
    await sending
  })

  it('does not abort when selecting the chat already active', async () => {
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)
    installFakeShell({
      host: 'word',
      adapter: { host: 'word', getContext: async () => context() } as unknown as HostAdapter,
    })

    const sending = useChatStore.getState().send('hello')
    await vi.waitFor(() => expect(useChatStore.getState().streaming).toBe(true))
    await vi.waitFor(() => expect(openStream).toHaveBeenCalled())
    const convId = useChatStore.getState().activeId!

    useChatStore.getState().selectChat(convId)
    expect(useChatStore.getState().streaming).toBe(true)
    expect(stream.aborted).toBe(false)

    stream.push({ type: 'done', requestId: 'r1' })
    await sending
  })

  it('abandons a send interrupted while its context is still being read', async () => {
    let release!: (ctx: DocumentContext) => void
    installFakeShell({
      host: 'word',
      adapter: {
        host: 'word',
        getContext: () =>
          new Promise<DocumentContext>((resolve) => {
            release = resolve
          }),
      } as unknown as HostAdapter,
    })

    const sending = useChatStore.getState().send('hello')
    // Streaming is claimed, but the loop has not opened a stream yet — the old
    // abort path had no active handle to abort, and the turn started anyway.
    await vi.waitFor(() => expect(useChatStore.getState().streaming).toBe(true))

    useChatStore.setState((s) => ({
      conversations: [
        ...s.conversations,
        {
          id: 'other',
          title: 'Other',
          messages: [],
          createdAt: 1,
          updatedAt: 1,
          docKey: 'doc:test',
        } satisfies Conversation,
      ],
    }))
    useChatStore.getState().selectChat('other')

    release(context())
    await sending

    expect(useChatStore.getState().streaming).toBe(false)
    expect(useChatStore.getState().activeId).toBe('other')
    expect(openStream).not.toHaveBeenCalled()
  })
})

describe('double-send guard', () => {
  it('rejects a second send while the first is still gathering context', async () => {
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)

    let release!: (ctx: DocumentContext) => void
    installFakeShell({
      host: 'word',
      adapter: {
        host: 'word',
        getContext: () =>
          new Promise<DocumentContext>((resolve) => {
            release = resolve
          }),
      } as unknown as HostAdapter,
    })

    const first = useChatStore.getState().send('first')
    // Same tick, before gatherContext resolves: the old code had not set
    // streaming yet and let this through.
    const second = useChatStore.getState().send('second')
    await second

    expect(useChatStore.getState().streaming).toBe(true)

    release(context())
    await tick()
    stream.push({ type: 'done', requestId: 'r1' })
    await first

    const conv = useChatStore.getState().conversations[0]
    const userMessages = conv.messages.filter((m) => m.role === 'user')
    expect(userMessages.map((m) => m.content)).toEqual(['first'])
  })
})

describe('adoptDocument', () => {
  it('discards proposals staged against the previous document', () => {
    installFakeShell({ host: 'word' })
    useProposalStore.setState({
      proposals: [
        {
          id: 'p1',
          description: 'edit',
          edit: { kind: 'replaceAll', text: 'x' } as never,
          turnId: '1',
        },
      ],
      lastResult: null,
      applying: false,
    })
    useChatStore.setState({
      conversations: [
        {
          id: 'a',
          title: 'A',
          messages: [],
          createdAt: 1,
          updatedAt: 1,
          docKey: 'doc:/a.docx',
        },
      ],
      activeId: 'a',
    })

    useChatStore.getState().adoptDocument('doc:/b.docx')

    expect(useProposalStore.getState().proposals).toEqual([])
    expect(useChatStore.getState().activeId).toBeNull()
  })
})

describe('conversation persistence', () => {
  it('debounces transcript writes while streaming, then flushes at round end', async () => {
    vi.useFakeTimers()
    const stream = makeStream()
    openStream.mockReturnValue(stream.handle)
    installFakeShell({
      host: 'word',
      adapter: { host: 'word', getContext: async () => context() } as unknown as HostAdapter,
    })

    /** Fake timers also flush microtasks; a few rounds drains the async
     *  generator's promise chain without advancing the debounce clock. */
    const flushMicrotasks = async () => {
      for (let i = 0; i < 8; i++) await vi.advanceTimersByTimeAsync(0)
    }

    const sending = useChatStore.getState().send('hello')
    await flushMicrotasks()
    expect(useChatStore.getState().streaming).toBe(true)

    stream.push({ type: 'start', requestId: 'r1', model: 'test/model' })
    stream.push({ type: 'delta', text: 'Hi' })
    await flushMicrotasks()
    expect(useChatStore.getState().conversations[0].messages.at(-1)?.content).toBe('Hi')

    // The write is debounced: localStorage still holds the empty conversation
    // that ensureConversation saved immediately.
    const stored = JSON.parse(
      window.localStorage.getItem('openofficellm:chat.conversations') ?? '[]',
    ) as Conversation[]
    expect(stored[0]?.messages ?? []).toHaveLength(0)

    // Still inside the debounce window.
    await vi.advanceTimersByTimeAsync(400)
    const stillStale = JSON.parse(
      window.localStorage.getItem('openofficellm:chat.conversations') ?? '[]',
    ) as Conversation[]
    expect(stillStale[0]?.messages ?? []).toHaveLength(0)

    // Crossing the window persists the in-progress transcript.
    await vi.advanceTimersByTimeAsync(150)
    const written = JSON.parse(
      window.localStorage.getItem('openofficellm:chat.conversations') ?? '[]',
    ) as Conversation[]
    expect(written[0].messages.map((m) => m.content)).toEqual(['hello', 'Hi'])

    stream.push({ type: 'done', requestId: 'r1' })
    await flushMicrotasks()
    await sending

    // Round end leaves the same transcript behind (no duplicated write).
    const flushed = JSON.parse(
      window.localStorage.getItem('openofficellm:chat.conversations') ?? '[]',
    ) as Conversation[]
    expect(flushed[0].messages.map((m) => m.content)).toEqual(['hello', 'Hi'])
  })

  it('prunes old conversations but keeps the active one', () => {
    const conversations: Conversation[] = Array.from({ length: 60 }, (_, i) => ({
      id: `c${i}`,
      title: `Chat ${i}`,
      messages: [],
      createdAt: i,
      updatedAt: i,
    }))
    // The active chat is the oldest, so it would be dropped by recency alone.
    const pruned = pruneConversations(conversations, 'c0')
    expect(pruned).toHaveLength(50)
    expect(pruned.some((c) => c.id === 'c0')).toBe(true)
    // The newest are retained; the middling old ones are the ones dropped.
    expect(pruned.some((c) => c.id === 'c59')).toBe(true)
    expect(pruned.some((c) => c.id === 'c5')).toBe(false)
  })

  it('surfaces a quota failure as a toast instead of silently dropping history', async () => {
    installFakeShell({ host: 'word' })
    vi.spyOn(window, 'localStorage', 'get').mockReturnValue({
      getItem: () => null,
      setItem: () => {
        throw new Error('QuotaExceededError')
      },
      removeItem: () => {},
      clear: () => {},
      key: () => null,
      length: 0,
    } as unknown as Storage)

    useChatStore.getState().newChat()
    useChatStore.getState().renameChat(useChatStore.getState().activeId!, 'Renamed')

    const toasts = useUiStore.getState().toasts
    expect(toasts).toHaveLength(1)
    expect(toasts[0]).toMatchObject({
      kind: 'error',
      message: expect.stringMatching(/storage is full/i),
    })
  })
})

// A tool that returns an image stores it on the host and hands the pane only
// a ref. The ref has to survive two trips: onto the transcript message, so the
// activity row can show it, and onto the next request, so the host can put the
// image in front of the model.
describe('tool result attachments', () => {
  const slideImage: AttachmentRef = {
    id: 'att-1',
    fileName: 'slide-1.png',
    kind: 'image',
    mimeType: 'image/png',
    tokenEstimate: 0,
  }

  /** Drive one tool round: the model calls `toolCall`, the pane runs it, and
   *  the request the next round opens is captured for inspection. */
  async function runToolRound(toolCall: ToolCall, outcome: ToolOutcome) {
    const first = makeStream()
    const second = makeStream()
    openStream.mockReturnValueOnce(first.handle).mockReturnValueOnce(second.handle)
    const exec = vi.fn(async () => outcome)
    installFakeShell({
      host: 'powerpoint',
      adapter: { host: 'powerpoint', getContext: async () => context() } as unknown as HostAdapter,
      exec,
    })

    const sending = useChatStore.getState().send('what is on slide 1?')
    await vi.waitFor(() => expect(openStream).toHaveBeenCalledTimes(1))
    const conversationId = useChatStore.getState().activeId!
    first.push({ type: 'tool_call', toolCall })
    first.push({ type: 'done', requestId: 'r1' })
    await vi.waitFor(() => expect(openStream).toHaveBeenCalledTimes(2))

    return {
      sending,
      second,
      conversationId,
      exec,
      wire: openStream.mock.calls[1][0] as { messages: ChatMessage[] },
    }
  }

  function toolMessageOf(messages: ChatMessage[]): ChatMessage | undefined {
    return messages.find((m) => m.role === 'tool')
  }

  it("puts a document tool's attachments on the transcript message and the next request", async () => {
    const { sending, second, conversationId, exec, wire } = await runToolRound(
      { id: 't1', name: 'read_image', arguments: '{"slide":1}' },
      { content: 'Slide 1 captured', isError: false, attachments: [slideImage] },
    )

    expect(exec).toHaveBeenCalledWith('read_image', '{"slide":1}')
    expect(toolMessageOf(storeMessages(conversationId))).toMatchObject({
      content: 'Slide 1 captured',
      toolCallId: 't1',
      toolName: 'read_image',
      attachments: [slideImage],
    })
    expect(toolMessageOf(wire.messages)?.attachments).toEqual([slideImage])

    // The round boundary flushes the transcript, so the ref is on disk too.
    const stored = JSON.parse(
      window.localStorage.getItem('openofficellm:chat.conversations') ?? '[]',
    ) as Conversation[]
    const storedChat = stored.find((c) => c.id === conversationId)
    expect(toolMessageOf(storedChat?.messages ?? [])?.attachments).toEqual([slideImage])

    second.push({ type: 'done', requestId: 'r2' })
    await sending
  })

  it("passes an MCP tool's attachments through the same path", async () => {
    mcpCall.mockResolvedValue({
      content: 'Screenshot captured',
      isError: false,
      attachments: [slideImage],
    })
    const toolCall: ToolCall = { id: 't1', name: 'mcp__slides__screenshot', arguments: '{}' }

    const { sending, second, conversationId, exec, wire } = await runToolRound(toolCall, {
      content: 'unused',
      isError: false,
    })

    expect(mcpCall).toHaveBeenCalledWith('mcp__slides__screenshot', {})
    expect(exec).not.toHaveBeenCalled()
    expect(toolMessageOf(storeMessages(conversationId))).toMatchObject({
      content: 'Screenshot captured',
      toolName: 'mcp__slides__screenshot',
      attachments: [slideImage],
    })
    expect(toolMessageOf(wire.messages)?.attachments).toEqual([slideImage])

    second.push({ type: 'done', requestId: 'r2' })
    await sending
  })

  it('leaves the attachments field off a result that produced no images', async () => {
    const { sending, second, conversationId, wire } = await runToolRound(
      { id: 't1', name: 'read_image', arguments: '{}' },
      { content: 'Nothing to show', isError: false },
    )

    const inTranscript = toolMessageOf(storeMessages(conversationId))!
    const onWire = toolMessageOf(wire.messages)!
    expect('attachments' in inTranscript).toBe(false)
    expect('attachments' in onWire).toBe(false)

    second.push({ type: 'done', requestId: 'r2' })
    await sending
  })
})
