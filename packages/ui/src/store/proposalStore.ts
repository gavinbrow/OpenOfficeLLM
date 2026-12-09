// Edits the model has proposed but that have not touched the document (P4.18).
//
// Only populated in `propose` mode. Direct and agentic apply as they go, so a
// non-empty list here always means "waiting on the user".

import { create } from 'zustand'
import type { Edit } from '@openofficellm/shared'
import { getAdapter } from '../host/bridge'
import type { ApplyResult, HostAdapter, SnapshotPayload } from '../host/adapter'
import { useChatStore } from './chatStore'

/** Apply a batch, or say plainly that this host cannot be written to.
 *
 *  `applyEdits` is optional on the adapter contract — the browser adapter
 *  omits it, because a web page is not ours to rewrite. Nothing should ever
 *  stage a proposal on such a host, but if something does, the user gets a
 *  refusal rather than a TypeError swallowed into "could not apply". */
async function applyOrRefuse(adapter: HostAdapter, edits: Edit[]): Promise<ApplyResult> {
  if (!adapter.applyEdits) {
    return { ok: false, summary: 'This host is read-only — nothing was changed.' }
  }
  return adapter.applyEdits(edits)
}

export interface Proposal {
  id: string
  /** One-line description shown in the review card. */
  description: string
  edit: Edit
  /** The conversation turn that produced it, so stale proposals from an
   *  earlier turn can be cleared when a new one starts. */
  turnId: string
}

export interface ProposalState {
  proposals: Proposal[]
  applying: boolean
  lastResult: { ok: boolean; message: string } | null

  add: (proposal: Omit<Proposal, 'id'>) => void
  discard: (id: string) => void
  discardAll: () => void
  applyAll: () => Promise<void>
  applyOne: (id: string) => Promise<void>
  clearResult: () => void
}

let counter = 0
function genId(): string {
  counter += 1
  return `prop_${Date.now().toString(36)}_${counter}`
}

interface CapturedSnapshot {
  snapshot: SnapshotPayload
  conversationId: string
}

/** Capture the document before accepting proposals.
 *
 *  Propose mode does not apply anything during the turn, so the pre-run
 *  snapshot would be stale by the time the user presses Apply — and could undo
 *  their own manual edits in between. Capturing here makes "Revert run" undo
 *  exactly the apply that changed the document. */
async function snapshotBeforeApply(): Promise<CapturedSnapshot | null> {
  const adapter = getAdapter()
  if (!adapter?.snapshot) return null
  const conversationId = useChatStore.getState().activeId ?? ''
  try {
    return { snapshot: await adapter.snapshot(), conversationId }
  } catch {
    // Applying must still work when the document is too large to snapshot.
    return null
  }
}

function recordApplied(captured: CapturedSnapshot | null): void {
  if (!captured) return
  const chat = useChatStore.getState()
  // A chat switch during the async capture/apply already cleared the live
  // snapshot; do not resurrect it in the new chat.
  if (chat.activeId !== captured.conversationId && captured.conversationId !== '') return
  chat.recordRunSnapshot(captured.snapshot, captured.conversationId, true)
}

export const useProposalStore = create<ProposalState>((set, get) => ({
  proposals: [],
  applying: false,
  lastResult: null,

  add: (proposal) => set((s) => ({ proposals: [...s.proposals, { ...proposal, id: genId() }] })),

  discard: (id) => set((s) => ({ proposals: s.proposals.filter((p) => p.id !== id) })),

  discardAll: () => set({ proposals: [], lastResult: null }),

  applyAll: async () => {
    const { proposals } = get()
    if (proposals.length === 0 || get().applying) return
    const adapter = getAdapter()
    if (!adapter) {
      set({ lastResult: { ok: false, message: 'No document is open.' } })
      return
    }
    set({ applying: true })
    const captured = await snapshotBeforeApply()
    try {
      // One applyEdits call for the whole batch: Word, Excel and PowerPoint
      // each group a single run into one undo record, so accepting five
      // proposals still reverts with one Ctrl+Z.
      const result = await applyOrRefuse(
        adapter,
        proposals.map((p) => p.edit),
      )
      if (result.ok) recordApplied(captured)
      set({
        applying: false,
        proposals: result.ok ? [] : get().proposals,
        lastResult: { ok: result.ok, message: result.summary },
      })
    } catch (e) {
      set({
        applying: false,
        lastResult: { ok: false, message: (e as Error).message ?? 'Could not apply the changes.' },
      })
    }
  },

  applyOne: async (id) => {
    const proposal = get().proposals.find((p) => p.id === id)
    if (!proposal || get().applying) return
    const adapter = getAdapter()
    if (!adapter) {
      set({ lastResult: { ok: false, message: 'No document is open.' } })
      return
    }
    set({ applying: true })
    const captured = await snapshotBeforeApply()
    try {
      const result = await applyOrRefuse(adapter, [proposal.edit])
      if (result.ok) recordApplied(captured)
      set((s) => ({
        applying: false,
        proposals: result.ok ? s.proposals.filter((p) => p.id !== id) : s.proposals,
        lastResult: { ok: result.ok, message: result.summary },
      }))
    } catch (e) {
      set({
        applying: false,
        lastResult: { ok: false, message: (e as Error).message ?? 'Could not apply the change.' },
      })
    }
  },

  clearResult: () => set({ lastResult: null }),
}))
