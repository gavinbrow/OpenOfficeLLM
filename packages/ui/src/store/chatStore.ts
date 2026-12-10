// Chat store: messages, streaming state, the tool-calling agent loop,
// send/cancel/retry/edit-and-resend, plus conversation history persisted to
// localStorage (host-side history is a later phase).
//
// The agent loop lives here rather than in the host service because Office.js
// only exists inside the pane's webview. The host streams a tool_call back, the
// pane executes it against the live document, appends the result, and re-sends —
// so the loop necessarily runs on this side of the wire.

import { create } from 'zustand'
import type {
  AttachmentRef,
  ChatMessage,
  ContentBlock,
  DocumentContext,
  EditMode,
  StreamEvent,
  ToolCall,
  ToolDefinition,
} from '@openofficellm/shared'
import { cancelChat, callMcpTool } from '../api/client'
import { openChatStream, type StreamHandle } from '../api/stream'
import { loadPersisted, savePersisted, isArray } from './persist'
import { useModelsStore } from './modelsStore'
import { useSettingsStore } from './settingsStore'
import { useContextStore } from './contextStore'
import { useProposalStore } from './proposalStore'
import { useUiStore } from './uiStore'
import { getHost, getAdapter, getDocumentKey, settingsHost, shell } from '../host/bridge'
import type { SnapshotPayload } from '../host/adapter'

/** Flatten message content to a string. The pane only ever produces string
 *  content — image content blocks are created host-side — so this is a
 *  defensive narrowing for places that historically assumed `content: string`
 *  (titles, logging, tool-result assembly). */
function textOf(content: string | ContentBlock[]): string {
  if (typeof content === 'string') return content
  return content
    .filter((b): b is Extract<ContentBlock, { type: 'text' }> => b.type === 'text')
    .map((b) => b.text)
    .join('')
}

export interface Conversation {
  id: string
  title: string
  messages: ChatMessage[]
  createdAt: number
  updatedAt: number
  /** Which document this chat belongs to (see `getDocumentKey`). Absent on
   *  conversations saved before chats were scoped per document; those are never
   *  auto-restored, only reachable from the sidebar. */
  docKey?: string
}

/** The pre-run document state kept so "Revert run" can undo a whole turn.
 *
 *  One snapshot is live at a time: a new direct/agentic turn replaces it, and
 *  switching or deleting the chat clears it. Propose mode captures at the
 *  moment its staged edits are applied instead, because nothing touches the
 *  document while the model is proposing. */
export interface RunSnapshot {
  /** Conversation whose run (or proposal apply) made the change. */
  conversationId: string
  snapshot: SnapshotPayload
  /** True once a write actually landed. A read-only run keeps its snapshot but
   *  shows no revert affordance. */
  changed: boolean
}

export interface ChatState {
  conversations: Conversation[]
  activeId: string | null
  streaming: boolean
  streamingRequestId: string | null
  /** Name of the tool currently executing, for the status line. */
  runningTool: string | null
  /** Accumulated session usage/cost. */
  usage: {
    promptTokens: number
    completionTokens: number
    totalTokens: number
    estimatedCostUsd: number
  }
  lastError: { code: string; message: string; retryable?: boolean } | null
  reconnecting: { attempt: number; backoffMs: number } | null
  /** Set when a turn ran out of tool steps. A quiet transcript note rather than
   *  an error: nothing failed, the model simply had more to do. */
  stepLimit: number | null
  /** Snapshot taken before the run that changed the document, if any. */
  runSnapshot: RunSnapshot | null

  /** Point the pane at the document it is running in, restoring that
   *  document's most recent chat and leaving other documents' chats alone. */
  adoptDocument: (docKey: string) => void
  newChat: () => void
  selectChat: (id: string) => void
  renameChat: (id: string, title: string) => void
  deleteChat: (id: string) => void

  /** Remember a snapshot (and optionally mark it as having changed the
   *  document). Used by the propose-apply path, which captures after the turn. */
  recordRunSnapshot: (snapshot: SnapshotPayload, conversationId: string, changed: boolean) => void
  /** Mark the live snapshot as having produced edits. */
  markRunChanged: (conversationId: string) => void
  /** Restore the pre-run snapshot and report the outcome as a toast. */
  revertRun: () => Promise<void>
  clearRunSnapshot: () => void

  send: (
    text: string,
    opts?: { mode?: EditMode; skillId?: string; agentId?: string },
  ) => Promise<void>
  cancel: () => Promise<void>
  retry: (messageId: string) => Promise<void>
  editAndResend: (messageId: string, newText: string) => Promise<void>
  clearError: () => void

  activeConversation: () => Conversation | null
}

const SESSION_KEY = 'chat.conversations'
const ACTIVE_KEY = 'chat.activeId'

/** How many conversations to keep in localStorage. Chats are small individually
 *  but the transcript also caches attachment text and long tool results; an
 *  uncapped list eventually exceeds the ~5 MB quota and every later write
 *  fails, so the user silently loses *all* history-in-progress. The active chat
 *  is always kept. */
const MAX_CONVERSATIONS = 50
/** Transcript writes are batched. Streaming appends a message per token; before
 *  this, each one re-serialized the entire history. */
const PERSIST_DEBOUNCE_MS = 500

function genId(prefix = 'id'): string {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`
}

function nowMs(): number {
  return Date.now()
}

function deriveTitle(text: string): string {
  const trimmed = text.trim().replace(/\s+/g, ' ')
  if (trimmed.length <= 40) return trimmed || 'New chat'
  return `${trimmed.slice(0, 40)}…`
}

function ensureConversation(set: SetState, get: GetState): Conversation {
  const state = get()
  const active = state.activeId ? state.conversations.find((c) => c.id === state.activeId) : null
  if (active) return active
  const conv: Conversation = {
    id: genId('conv'),
    title: 'New chat',
    messages: [],
    createdAt: nowMs(),
    updatedAt: nowMs(),
    docKey: getDocumentKey(),
  }
  // Route the insertion through `set`: mutating the object returned by
  // getState() bypasses zustand's subscribers (and React's snapshot), so the
  // sidebar did not learn about a chat created by the first send.
  set((s) => {
    const conversations = [conv, ...s.conversations]
    persistConversations(conversations, conv.id, true)
    return { conversations, activeId: conv.id }
  })
  return conv
}

/** Keep the active chat plus the most recently updated ones. Exported for the
 *  prune regression test; not part of the public store surface. */
export function pruneConversations(
  conversations: Conversation[],
  activeId: string | null,
): Conversation[] {
  if (conversations.length <= MAX_CONVERSATIONS) return conversations
  const byRecency = [...conversations].sort((a, b) => b.updatedAt - a.updatedAt)
  const keep = new Set(byRecency.slice(0, MAX_CONVERSATIONS).map((c) => c.id))
  if (activeId && !keep.has(activeId)) {
    // Make room for the active conversation rather than exceeding the cap: the
    // least-recently used entry is the right one to give up.
    const victim = byRecency[MAX_CONVERSATIONS - 1]
    if (victim) keep.delete(victim.id)
    keep.add(activeId)
  }
  return conversations.filter((c) => keep.has(c.id))
}

let persistTimer: ReturnType<typeof setTimeout> | null = null
let pendingConversations: Conversation[] | null = null
let pendingActiveId: string | null = null
let persistFailureReported = false

/** Tell the user once per session that history is no longer being saved. A
 *  toast per token would be worse than the silence it replaces. */
function reportPersistFailure(): void {
  if (persistFailureReported) return
  persistFailureReported = true
  useUiStore.getState().toast({
    kind: 'error',
    message:
      "Chat history couldn't be saved — browser storage is full. Delete older conversations to free space.",
  })
}

/** Write any pending transcript now. Called at the end of each agent round, on
 *  chat switches, and from tests. */
export function flushChatPersistence(): void {
  if (persistTimer !== null) {
    clearTimeout(persistTimer)
    persistTimer = null
  }
  if (!pendingConversations) return
  const conversations = pendingConversations
  const activeId = pendingActiveId
  pendingConversations = null
  pendingActiveId = null
  if (!savePersisted(SESSION_KEY, pruneConversations(conversations, activeId))) {
    reportPersistFailure()
  }
}

function persistConversations(
  conversations: Conversation[],
  activeId: string | null,
  immediate = false,
): void {
  // `activeId` is one short string: write it right away so a reload reopens the
  // right chat even while the (large) transcript write is still debounced.
  savePersisted(ACTIVE_KEY, activeId)
  pendingConversations = conversations
  pendingActiveId = activeId
  if (immediate) {
    flushChatPersistence()
    return
  }
  if (persistTimer !== null) clearTimeout(persistTimer)
  persistTimer = setTimeout(flushChatPersistence, PERSIST_DEBOUNCE_MS)
}

let activeStream: StreamHandle | null = null
// Monotonic generation counter. `runTurn` captures the current value and bails
// out of its event loop if the value changed (a newer send/retry/edit started).
// This prevents a stale stream's late events from corrupting a newer
// conversation — e.g. user switches chats or sends again before the prior
// stream's `finally` runs.
let streamGeneration = 0

/** Stop the in-flight turn, if any, and reset the streaming state.
 *
 *  Bumping the generation is what stops the loop: its next checkpoint (before
 *  a round or a tool call) notices the mismatch and returns instead of running
 *  more tools against whatever document is now in front of the user. Without
 *  this, switching chats mid-stream left the loop writing into a conversation
 *  nobody was looking at while `streaming` stayed true in the new one.
 *
 *  Returns the host request id so the caller can tell the host to tear down its
 *  stream. */
function abortActiveTurn(set: SetState, get: GetState): string | null {
  const state = get()
  if (!state.streaming) return null
  const reqId = state.streamingRequestId
  streamGeneration++
  activeStream?.abort()
  activeStream = null
  set({ streaming: false, streamingRequestId: null, reconnecting: null, runningTool: null })
  // The abandoned turn's transcript still belongs on disk even though the loop
  // has stopped; don't let a debounced write die with the generation.
  flushChatPersistence()
  return reqId
}

/** Best-effort host-side cancel for a turn we just abandoned. */
function notifyCancel(reqId: string | null): void {
  if (!reqId) return
  void cancelChat(reqId).catch(() => {
    // best-effort
  })
}

/** Resolve the edit mode for a turn. */
function resolveMode(override?: EditMode): EditMode {
  if (override) return override
  const settings = useSettingsStore.getState().settings
  return settings.defaultMode[settingsHost()]
}

/**
 * Gather the document context to attach to a turn.
 *
 * Explicit context chips win — if the user picked what to include, that is the
 * answer. Otherwise we read the host's default scope automatically. Auto-attach
 * is what makes the first message of a conversation work: without it the model
 * has to spend a round trip on a read tool before it can answer "summarize
 * this", and a model that decides not to bother answers about nothing at all.
 */
async function gatherContext(): Promise<DocumentContext | undefined> {
  const explicit = useContextStore.getState().toDocumentContext()
  if (explicit) return explicit

  const adapter = getAdapter()
  if (!adapter) return undefined
  const settings = useSettingsStore.getState().settings
  const scope = settings.defaultContext[adapter.host]
  if (scope === 'none') return undefined
  try {
    return await adapter.getContext(scope)
  } catch {
    // A document that cannot be read is not a reason to refuse to chat.
    return undefined
  }
}

/** Collect attachment refs for the turn. Unlike `gatherContext`, attachments
 *  have no auto-attach fallback — if the user dropped files, the chips are in
 *  the store; if not, the list is empty. */
function gatherAttachments(): AttachmentRef[] {
  return useContextStore.getState().toAttachments()
}

export const useChatStore = create<ChatState>((set, get) => ({
  conversations: loadPersisted<Conversation[]>(
    SESSION_KEY,
    [],
    (v): v is Conversation[] =>
      isArray(v) &&
      v.every((c) => c && typeof c === 'object' && isArray((c as Conversation).messages)),
  ),
  activeId: loadPersisted<string | null>(
    ACTIVE_KEY,
    null,
    (v): v is string | null => v === null || typeof v === 'string',
  ),
  streaming: false,
  streamingRequestId: null,
  runningTool: null,
  usage: { promptTokens: 0, completionTokens: 0, totalTokens: 0, estimatedCostUsd: 0 },
  lastError: null,
  reconnecting: null,
  stepLimit: null,
  runSnapshot: null,

  adoptDocument: (docKey) => {
    const active = get().conversations.find((c) => c.id === get().activeId)
    if (active?.docKey === docKey) return
    // A different document means a different conversation: an in-flight turn
    // belongs to the one we are leaving.
    notifyCancel(abortActiveTurn(set, get))
    set((s) => {
      const mine = s.conversations
        .filter((c) => c.docKey === docKey)
        .sort((a, b) => b.updatedAt - a.updatedAt)
      const activeId = mine[0]?.id ?? null
      savePersisted(ACTIVE_KEY, activeId)
      return { activeId, lastError: null, stepLimit: null, runSnapshot: null }
    })
    // Proposals were staged against the previous document/tab; they are not
    // applicable here.
    useProposalStore.getState().discardAll()
  },

  newChat: () => {
    notifyCancel(abortActiveTurn(set, get))
    const conv: Conversation = {
      id: genId('conv'),
      title: 'New chat',
      messages: [],
      createdAt: nowMs(),
      updatedAt: nowMs(),
      docKey: getDocumentKey(),
    }
    set((s) => {
      const conversations = [conv, ...s.conversations]
      persistConversations(conversations, conv.id, true)
      return {
        conversations,
        activeId: conv.id,
        lastError: null,
        stepLimit: null,
        runSnapshot: null,
      }
    })
    useProposalStore.getState().discardAll()
  },

  selectChat: (id) => {
    const switching = id !== get().activeId
    if (switching) notifyCancel(abortActiveTurn(set, get))
    savePersisted(ACTIVE_KEY, id)
    set({
      activeId: id,
      lastError: null,
      stepLimit: null,
      // A snapshot belongs to the chat that produced it; showing its revert
      // button in another chat would target a document state this chat never
      // touched.
      ...(switching ? { runSnapshot: null } : {}),
    })
    useProposalStore.getState().discardAll()
  },

  renameChat: (id, title) =>
    set((s) => {
      const conversations = s.conversations.map((c) =>
        c.id === id ? { ...c, title: title.trim() || c.title, updatedAt: nowMs() } : c,
      )
      persistConversations(conversations, s.activeId, true)
      return { conversations }
    }),

  deleteChat: (id) => {
    if (get().activeId === id) notifyCancel(abortActiveTurn(set, get))
    set((s) => {
      const conversations = s.conversations.filter((c) => c.id !== id)
      const activeId = s.activeId === id ? (conversations[0]?.id ?? null) : s.activeId
      persistConversations(conversations, activeId, true)
      // Deleting the chat that owns the live snapshot (or the active one, whose
      // document state may now be reused by another chat) makes it stale.
      const clearSnapshot = s.activeId === id || s.runSnapshot?.conversationId === id
      return {
        conversations,
        activeId,
        ...(clearSnapshot ? { runSnapshot: null } : {}),
      }
    })
  },

  send: async (text, opts) => {
    const state = get()
    if (state.streaming) return
    const trimmed = text.trim()
    if (!trimmed) return

    const models = useModelsStore.getState()
    const modelId = models.selectedModelId
    if (!modelId) {
      set({ lastError: { code: 'no_model', message: 'Select a model first.' } })
      return
    }

    const mode = resolveMode(opts?.mode)
    // Claim the streaming flag before the first `await`. Checking it and only
    // setting it after gatherContext() left a window in which a second
    // Enter/Send saw streaming=false and started a parallel turn — two loops
    // writing into the same transcript with interleaved deltas.
    set({ streaming: true, streamingRequestId: null, lastError: null, stepLimit: null })
    const generationAtClaim = streamGeneration
    const context = await gatherContext()
    // A chat switch/delete/cancel during the read bumps the generation. The
    // turn must stop here, before it creates a conversation or starts a loop
    // that would immediately re-flag `streaming` in the newly selected chat.
    if (streamGeneration !== generationAtClaim) return
    const attachments = gatherAttachments()

    // A new turn supersedes anything staged by the previous one. Leaving stale
    // proposals visible invites applying an edit the user has since talked the
    // model out of.
    useProposalStore.getState().discardAll()

    const conv = ensureConversation(set, get)
    const userMsg: ChatMessage = {
      id: genId('msg'),
      role: 'user',
      content: trimmed,
      createdAt: nowMs(),
    }
    const baseMessages = [...conv.messages, userMsg]
    const updatedConv: Conversation = {
      ...conv,
      title: conv.messages.length === 0 ? deriveTitle(trimmed) : conv.title,
      messages: baseMessages,
      updatedAt: nowMs(),
    }
    set((s) => {
      const conversations = s.conversations.map((c) => (c.id === updatedConv.id ? updatedConv : c))
      persistConversations(conversations, updatedConv.id)
      return {
        conversations,
        streaming: true,
        streamingRequestId: null,
        lastError: null,
        stepLimit: null,
      }
    })

    await runAgentLoop(set, get, {
      conversationId: conv.id,
      history: baseMessages,
      model: modelId,
      mode,
      context,
      attachments,
      skillId: opts?.skillId,
      agentId: opts?.agentId,
    })
  },

  cancel: async () => {
    const reqId = abortActiveTurn(set, get)
    // If reqId is null (start event hasn't arrived yet), the host tears down its
    // orphan stream when it sees the client disconnect.
    if (!reqId) return
    try {
      await cancelChat(reqId)
    } catch {
      // best-effort
    }
  },

  retry: async (messageId) => {
    const state = get()
    if (state.streaming) return
    const conv = state.activeConversation()
    if (!conv) return
    const idx = conv.messages.findIndex((m) => m.id === messageId)
    if (idx < 0) return
    const target = conv.messages[idx]
    if (target.role !== 'assistant') return
    // Regenerate the assistant answer using the full prior context. Resending
    // just the last user text would discard the entire preceding conversation.
    const prior = conv.messages.slice(0, idx)
    if (prior.length === 0) return
    const modelId = useModelsStore.getState().selectedModelId
    if (!modelId) {
      set({ lastError: { code: 'no_model', message: 'Select a model first.' } })
      return
    }
    const mode = resolveMode()
    // Same synchronous claim as send(): the guard below the initial `if
    // (streaming)` must not race a second retry through gatherContext().
    set({ streaming: true, streamingRequestId: null, lastError: null, stepLimit: null })
    const generationAtClaim = streamGeneration
    const context = await gatherContext()
    if (streamGeneration !== generationAtClaim) return
    // Attachments are read live from the store, so a retry sends whatever chips
    // are currently attached — not what was attached on the original send. If
    // the user removed a file before retrying, it isn't re-sent.
    const attachments = gatherAttachments()
    useProposalStore.getState().discardAll()

    const updatedConv: Conversation = { ...conv, messages: prior, updatedAt: nowMs() }
    set((s) => {
      const conversations = s.conversations.map((c) => (c.id === conv.id ? updatedConv : c))
      persistConversations(conversations, conv.id)
      return {
        conversations,
        streaming: true,
        streamingRequestId: null,
        lastError: null,
        stepLimit: null,
      }
    })
    await runAgentLoop(set, get, {
      conversationId: conv.id,
      history: prior,
      model: modelId,
      mode,
      context,
      attachments,
    })
  },

  editAndResend: async (messageId, newText) => {
    const state = get()
    if (state.streaming) return
    const trimmed = newText.trim()
    if (!trimmed) return
    const conv = state.activeConversation()
    if (!conv) return
    const idx = conv.messages.findIndex((m) => m.id === messageId)
    if (idx < 0) return
    const target = conv.messages[idx]
    if (target.role !== 'user') return
    const modelId = useModelsStore.getState().selectedModelId
    if (!modelId) {
      set({ lastError: { code: 'no_model', message: 'Select a model first.' } })
      return
    }
    const truncated = conv.messages.slice(0, idx)
    const edited: ChatMessage = { ...target, content: trimmed, createdAt: nowMs() }
    const history = [...truncated, edited]
    const mode = resolveMode()
    set({ streaming: true, streamingRequestId: null, lastError: null, stepLimit: null })
    const generationAtClaim = streamGeneration
    const context = await gatherContext()
    if (streamGeneration !== generationAtClaim) return
    // Same live-read as retry: a chip the user removed before resending the
    // edit isn't re-sent.
    const attachments = gatherAttachments()
    useProposalStore.getState().discardAll()

    const updatedConv: Conversation = { ...conv, messages: history, updatedAt: nowMs() }
    set((s) => {
      const conversations = s.conversations.map((c) => (c.id === conv.id ? updatedConv : c))
      persistConversations(conversations, conv.id)
      return {
        conversations,
        streaming: true,
        streamingRequestId: null,
        lastError: null,
        stepLimit: null,
      }
    })
    await runAgentLoop(set, get, {
      conversationId: conv.id,
      history,
      model: modelId,
      mode,
      context,
      attachments,
    })
  },

  clearError: () => set({ lastError: null }),

  recordRunSnapshot: (snapshot, conversationId, changed) =>
    set({ runSnapshot: { conversationId, snapshot, changed } }),

  markRunChanged: (conversationId) =>
    set((s) =>
      s.runSnapshot && s.runSnapshot.conversationId === conversationId
        ? { runSnapshot: { ...s.runSnapshot, changed: true } }
        : {},
    ),

  revertRun: async () => {
    const run = get().runSnapshot
    if (!run) return
    const adapter = getAdapter()
    if (!adapter?.restore) {
      set({ runSnapshot: null })
      useUiStore.getState().toast({
        kind: 'error',
        message: 'No document is open, so the last run cannot be reverted automatically.',
      })
      return
    }
    try {
      await adapter.restore(run.snapshot)
      set({ runSnapshot: null })
      useUiStore.getState().toast({ kind: 'success', message: 'Reverted the last run.' })
    } catch (e) {
      // Clear either way: a snapshot that failed to restore (an oversized Word
      // document, a sheet that no longer exists) will not work on a retry.
      set({ runSnapshot: null })
      useUiStore.getState().toast({
        kind: 'error',
        message: `Could not revert the last run: ${(e as Error).message ?? 'unknown error'}`,
      })
    }
  },

  clearRunSnapshot: () => set({ runSnapshot: null }),

  activeConversation: () => {
    const s = get()
    return s.conversations.find((c) => c.id === s.activeId) ?? null
  },
}))

type SetState = (partial: Partial<ChatState> | ((s: ChatState) => Partial<ChatState>)) => void
type GetState = () => ChatState

interface TurnOptions {
  conversationId: string
  /** Conversation so far, ending with the user message being answered. */
  history: ChatMessage[]
  model: string
  mode: EditMode
  context?: DocumentContext
  /** Attachment refs for this turn — text/image files the user dropped onto
   *  the composer. Only round 0 carries them; later rounds would multiply the
   *  payload and the model already has the content in history. */
  attachments?: AttachmentRef[]
  skillId?: string
  agentId?: string
}

/** Append a message to a conversation and persist. */
function appendMessage(set: SetState, conversationId: string, message: ChatMessage): void {
  set((s) => {
    const conv = s.conversations.find((c) => c.id === conversationId)
    if (!conv) return {}
    const messages = [...conv.messages, message]
    const conversations = s.conversations.map((c) =>
      c.id === conv.id ? { ...conv, messages, updatedAt: nowMs() } : c,
    )
    persistConversations(conversations, conv.id)
    return { conversations }
  })
}

function updateMessage(
  set: SetState,
  conversationId: string,
  messageId: string,
  mutate: (m: ChatMessage) => ChatMessage,
): void {
  set((s) => {
    // Apply deltas to the conversation that was active when the stream started,
    // NOT whatever is active now — switching chats mid-stream must not retarget
    // the stream onto a different conversation.
    const conv = s.conversations.find((c) => c.id === conversationId)
    if (!conv) return {}
    const messages = conv.messages.map((m) => (m.id === messageId ? mutate(m) : m))
    const conversations = s.conversations.map((c) =>
      c.id === conv.id ? { ...conv, messages, updatedAt: nowMs() } : c,
    )
    persistConversations(conversations, conv.id)
    return { conversations }
  })
}

/**
 * Capture the document state before a direct/agentic run's first tool call.
 *
 * Propose mode is deliberately skipped: it only stages edits, so its snapshot
 * is taken when the user applies them (see proposalStore). A failed snapshot
 * must not stop the run — the model can still answer and edit; the user simply
 * loses the one-click revert.
 */
async function captureRunSnapshot(
  set: SetState,
  conversationId: string,
  myGeneration: number,
): Promise<void> {
  const adapter = getAdapter()
  if (!adapter?.snapshot) {
    if (streamGeneration === myGeneration) set({ runSnapshot: null })
    return
  }
  try {
    const snapshot = await adapter.snapshot()
    if (streamGeneration !== myGeneration) return
    set({ runSnapshot: { conversationId, snapshot, changed: false } })
  } catch {
    if (streamGeneration !== myGeneration) return
    set({ runSnapshot: null })
  }
}

/**
 * Run a turn to completion, including any rounds of tool calling.
 *
 * Each round appends its own assistant message, so the transcript reads as
 * "thought → called a tool → result → answer" rather than collapsing everything
 * into one bubble with no explanation of where the numbers came from.
 */
async function runAgentLoop(set: SetState, get: GetState, opts: TurnOptions): Promise<void> {
  const myGeneration = ++streamGeneration
  const { conversationId, model, mode, context, attachments, skillId, agentId } = opts

  const settings = useSettingsStore.getState().settings
  const agent = agentId ? settings.agents.find((a) => a.id === agentId && a.enabled) : undefined
  const effectiveMode = agent?.mode ?? mode
  const effectiveModel = agent?.model ?? model

  // Snapshot before the first tool call, when the document is still exactly as
  // the user left it. Propose mode does not touch the document during the turn,
  // so it captures at apply time instead.
  if (effectiveMode !== 'propose') {
    await captureRunSnapshot(set, conversationId, myGeneration)
    if (streamGeneration !== myGeneration) return
  }
  // One cap for both modes. Propose mode still drives the same tool loop — a
  // formatting pass reads the document, makes several edits and re-reads to
  // check itself — so a separate, tighter budget there only ever abandoned the
  // work partway through.
  const stepCap = Math.max(1, settings.agenticStepCap)

  const host = getHost()
  // Write tools are pointless without a document, and withheld entirely when
  // the user has set the context scope to none.
  const scope = settings.defaultContext[settingsHost(host)]
  const tools: ToolDefinition[] = shell().toolCatalog(
    host,
    scope !== 'none' && agent?.tools !== false,
  )

  let working = [...opts.history]

  try {
    for (let round = 0; round < stepCap; round++) {
      if (streamGeneration !== myGeneration) return

      const assistantId = genId('asst')
      appendMessage(set, conversationId, {
        id: assistantId,
        role: 'assistant',
        content: '',
        model: effectiveModel,
        createdAt: nowMs(),
      })

      const result = await runOneRound(set, get, myGeneration, conversationId, assistantId, {
        conversationId,
        // Only the first round carries the document snapshot: re-sending it on
        // every round would multiply a large document by the round count, and
        // the model already has it in history.
        context: round === 0 ? context : undefined,
        messages: working,
        model: effectiveModel,
        mode: effectiveMode,
        skillId: round === 0 ? skillId : undefined,
        tools: tools.length > 0 ? tools : undefined,
        // Same round-0-only logic as `context`: re-sending attachments every
        // round would multiply the payload, and the model already has them in
        // history.
        attachments: round === 0 ? attachments : undefined,
      })

      if (result.aborted) return
      if (result.error) return

      const assistantMsg: ChatMessage = {
        role: 'assistant',
        content: result.content,
        ...(result.toolCalls.length > 0 ? { toolCalls: result.toolCalls } : {}),
      }
      working = [...working, assistantMsg]

      if (result.toolCalls.length === 0) return

      // Execute every tool the model asked for, then loop with the results.
      const toolMessages: ChatMessage[] = []
      for (const call of result.toolCalls) {
        if (streamGeneration !== myGeneration) return
        set({ runningTool: call.name })
        const outcome = await executeToolCall(call, effectiveMode)
        if (!outcome.isError && effectiveMode !== 'propose' && shell().isWriteTool(call.name)) {
          // This write landed: the pre-run snapshot is now worth offering as
          // "Revert run". Propose mode stages instead of writing, so it is
          // excluded (its apply path records the snapshot itself).
          get().markRunChanged(conversationId)
        }
        const toolMsg: ChatMessage = {
          id: genId('tool'),
          role: 'tool',
          content: outcome.content,
          toolCallId: call.id,
          toolName: call.name,
          createdAt: nowMs(),
          ...(outcome.attachments && outcome.attachments.length > 0
            ? { attachments: outcome.attachments }
            : {}),
        }
        appendMessage(set, conversationId, toolMsg)
        toolMessages.push({
          role: 'tool',
          content: outcome.content,
          toolCallId: call.id,
          toolName: call.name,
          ...(outcome.attachments && outcome.attachments.length > 0
            ? { attachments: outcome.attachments }
            : {}),
        })
      }
      set({ runningTool: null })
      working = [...working, ...toolMessages]
      // A round boundary is a natural durable point: the tool results the next
      // round depends on should survive a reload even if the browser is closed
      // while the model is still thinking.
      flushChatPersistence()
    }

    // Ran out of rounds with the model still wanting tools. Not an error — the
    // work so far stands — so it goes in the transcript, not the error banner.
    if (streamGeneration === myGeneration) set({ stepLimit: stepCap })
  } finally {
    if (streamGeneration === myGeneration) {
      set({ streaming: false, streamingRequestId: null, reconnecting: null, runningTool: null })
      activeStream = null
      // Round end / idle: the debounce may still be holding the final tokens.
      flushChatPersistence()
    }
  }
}

interface RoundResult {
  content: string
  toolCalls: ToolCall[]
  aborted: boolean
  error: boolean
}

async function runOneRound(
  set: SetState,
  get: GetState,
  myGeneration: number,
  conversationId: string,
  assistantId: string,
  payload: {
    conversationId?: string
    messages: ChatMessage[]
    model: string
    mode: EditMode
    context?: DocumentContext
    skillId?: string
    tools?: ToolDefinition[]
    attachments?: AttachmentRef[]
  },
): Promise<RoundResult> {
  const wire = {
    ...payload,
    messages: payload.messages.map((m) => ({
      role: m.role,
      content: m.content,
      ...(m.toolCalls ? { toolCalls: m.toolCalls } : {}),
      ...(m.toolCallId ? { toolCallId: m.toolCallId } : {}),
      ...(m.toolName ? { toolName: m.toolName } : {}),
      ...(m.attachments && m.attachments.length > 0 ? { attachments: m.attachments } : {}),
    })),
  }

  const handle = openChatStream(
    wire,
    { maxReconnects: 2 },
    {
      onReconnect: (attempt, backoffMs) => {
        if (streamGeneration === myGeneration) set(() => ({ reconnecting: { attempt, backoffMs } }))
      },
      onReconnectFailed: () => {
        if (streamGeneration === myGeneration) set(() => ({ reconnecting: null }))
      },
    },
  )
  activeStream = handle

  let content = ''
  const toolCalls: ToolCall[] = []

  for await (const ev of handle.events) {
    if (streamGeneration !== myGeneration)
      return { content, toolCalls, aborted: true, error: false }
    const streamEv = ev as StreamEvent
    switch (streamEv.type) {
      case 'start':
        set({ streamingRequestId: streamEv.requestId, reconnecting: null })
        updateMessage(set, conversationId, assistantId, (m) => ({ ...m, model: streamEv.model }))
        break
      case 'delta':
        content += streamEv.text
        updateMessage(set, conversationId, assistantId, (m) => ({
          ...m,
          // The pane only ever streams text deltas into `content`; image
          // blocks are host-side, so this narrows defensively to keep the
          // accumulator a string.
          content: textOf(m.content) + streamEv.text,
        }))
        break
      case 'reasoning':
        // Kept out of `content` entirely. It renders in its own collapsed block
        // and is stripped before history goes back upstream.
        updateMessage(set, conversationId, assistantId, (m) => ({
          ...m,
          reasoning: (m.reasoning ?? '') + streamEv.text,
        }))
        break
      case 'tool_call':
        toolCalls.push(streamEv.toolCall)
        updateMessage(set, conversationId, assistantId, (m) => ({
          ...m,
          toolCalls: [...(m.toolCalls ?? []), streamEv.toolCall],
        }))
        break
      case 'usage':
        set((s) => ({
          usage: {
            promptTokens: s.usage.promptTokens + streamEv.promptTokens,
            completionTokens: s.usage.completionTokens + streamEv.completionTokens,
            totalTokens: s.usage.totalTokens + streamEv.totalTokens,
            estimatedCostUsd: s.usage.estimatedCostUsd,
          },
        }))
        break
      case 'cost':
        set((s) => ({
          usage: {
            ...s.usage,
            estimatedCostUsd: s.usage.estimatedCostUsd + streamEv.estimatedCostUsd,
          },
        }))
        break
      case 'done':
        return { content, toolCalls, aborted: false, error: false }
      case 'error':
        if (streamGeneration === myGeneration) {
          set({
            streaming: false,
            streamingRequestId: null,
            reconnecting: null,
            runningTool: null,
            lastError: {
              code: streamEv.code,
              message: streamEv.message,
              retryable: streamEv.retryable,
            },
          })
          updateMessage(set, conversationId, assistantId, (m) =>
            textOf(m.content).length === 0 ? { ...m, content: `⚠️ ${streamEv.message}` } : m,
          )
          activeStream = null
        }
        return { content, toolCalls, aborted: false, error: true }
    }
  }
  return { content, toolCalls, aborted: false, error: false }
}

/** Route a tool call to the pane (document tools) or the host (MCP tools). */
async function executeToolCall(
  call: ToolCall,
  mode: EditMode,
): Promise<{ content: string; isError: boolean; attachments?: AttachmentRef[] }> {
  if (call.name.startsWith('mcp__')) {
    // MCP tools run in the host service, which enforces consent. MCP output is
    // untrusted data: it comes back as a tool result for the model to read, and
    // can only reach the document by the model calling a document tool, which
    // still passes through the active edit mode.
    try {
      const result = await callMcpTool(call.name, safeParse(call.arguments))
      return {
        content: result.content,
        isError: result.isError,
        ...(result.attachments && result.attachments.length > 0
          ? { attachments: result.attachments }
          : {}),
      }
    } catch (e) {
      return { content: `MCP call failed: ${(e as Error).message}`, isError: true }
    }
  }

  const adapter = getAdapter()
  if (!adapter) {
    return {
      content:
        'No document is open. This add-in is running outside a supported Office app, so document tools are unavailable.',
      isError: true,
    }
  }
  return shell().executeDocumentTool(call.name, call.arguments, {
    adapter,
    mode,
    propose: (edit, description) => {
      useProposalStore.getState().add({ edit, description, turnId: String(streamGeneration) })
    },
  })
}

function safeParse(json: string): Record<string, unknown> {
  try {
    const v = JSON.parse(json || '{}')
    return v && typeof v === 'object' ? (v as Record<string, unknown>) : {}
  } catch {
    return {}
  }
}
