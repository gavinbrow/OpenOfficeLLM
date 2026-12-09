// The visible half of the snapshot safety net: a "Revert run" button appears
// after a run that changed the document, and clicking it calls adapter.restore.

import { describe, it, expect, beforeEach, vi } from 'vitest'
import { render, screen } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { ProposedEdits } from '../ProposedEdits'
import { useChatStore } from '../../store/chatStore'
import { useProposalStore } from '../../store/proposalStore'
import { useUiStore } from '../../store/uiStore'
import { installFakeShell } from '../../test/fakeShell'
import type { HostAdapter, SnapshotPayload } from '../../host/adapter'

function snapshot(): SnapshotPayload {
  return {
    id: 'snap_1',
    host: 'word',
    createdAt: new Date(0).toISOString(),
    sizeBytes: 10,
    data: { kind: 'ooxml', ooxml: '<w:document/>' },
  }
}

function adapter(restore: (snap: SnapshotPayload) => Promise<void>): HostAdapter {
  return {
    host: 'word',
    getContext: async () => ({ host: 'word', scope: 'selection', text: '', tokenEstimate: 0 }),
    search: async () => [],
    restore,
  } as unknown as HostAdapter
}

beforeEach(() => {
  window.localStorage.clear()
  useProposalStore.setState({ proposals: [], lastResult: null, applying: false })
  useUiStore.setState({ toasts: [] })
  useChatStore.setState({ runSnapshot: null, streaming: false })
})

describe('Revert run affordance', () => {
  it('restores the snapshot, clears it, and toasts on success', async () => {
    const snap = snapshot()
    const restore = vi.fn(async () => undefined)
    installFakeShell({ host: 'word', adapter: adapter(restore) })
    useChatStore.getState().recordRunSnapshot(snap, 'c1', true)

    const user = userEvent.setup()
    render(<ProposedEdits />)
    await user.click(screen.getByRole('button', { name: 'Revert last run' }))

    expect(restore).toHaveBeenCalledWith(snap)
    await vi.waitFor(() => expect(useChatStore.getState().runSnapshot).toBeNull())
    expect(useUiStore.getState().toasts.at(-1)).toMatchObject({ kind: 'success' })
    expect(screen.queryByRole('button', { name: 'Revert last run' })).not.toBeInTheDocument()
  })

  it('stays hidden when the run did not change the document', () => {
    installFakeShell({ host: 'word', adapter: adapter(async () => undefined) })
    useChatStore.getState().recordRunSnapshot(snapshot(), 'c1', false)

    render(<ProposedEdits />)
    expect(screen.queryByRole('button', { name: 'Revert last run' })).not.toBeInTheDocument()
  })

  it('surfaces a restore failure as an error toast', async () => {
    installFakeShell({
      host: 'word',
      adapter: adapter(async () => {
        throw new Error('document too large')
      }),
    })
    useChatStore.getState().recordRunSnapshot(snapshot(), 'c1', true)

    const user = userEvent.setup()
    render(<ProposedEdits />)
    await user.click(screen.getByRole('button', { name: 'Revert last run' }))

    await vi.waitFor(() => {
      expect(useUiStore.getState().toasts.at(-1)).toMatchObject({ kind: 'error' })
    })
    expect(useUiStore.getState().toasts.at(-1)?.message).toMatch(/document too large/i)
  })
})
