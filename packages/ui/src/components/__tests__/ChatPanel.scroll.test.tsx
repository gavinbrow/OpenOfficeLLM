// The transcript's scroll listener must be removed on unmount.
//
// It is attached by a callback ref (the scroll container mounts later, when the
// EmptyState gives way to the transcript). The original cleanup was stored on
// the element and never invoked, so unmounting the panel left the listener
// holding the component's state closure.

import { describe, it, expect, beforeEach, vi } from 'vitest'
import { render } from '@testing-library/react'
import { ChatPanel } from '../ChatPanel'
import { useChatStore } from '../../store/chatStore'
import { useSettingsStore } from '../../store/settingsStore'
import { installFakeShell } from '../../test/fakeShell'

installFakeShell({ host: 'word' })

beforeEach(() => {
  useChatStore.setState({
    conversations: [
      {
        id: 'c1',
        title: 'Chat',
        messages: [
          { id: 'm1', role: 'user', content: 'hello', createdAt: 1 },
          { id: 'm2', role: 'assistant', content: 'hi', createdAt: 2 },
        ],
        createdAt: 1,
        updatedAt: 2,
        docKey: 'doc:test',
      },
    ],
    activeId: 'c1',
    streaming: false,
    stepLimit: null,
    lastError: null,
    reconnecting: null,
  })
  useSettingsStore.setState({ settings: { ...useSettingsStore.getState().settings } })
})

describe('ChatPanel scroll listener', () => {
  it('removes the scroll listener when the panel unmounts', () => {
    const add = vi.spyOn(HTMLDivElement.prototype, 'addEventListener')
    const remove = vi.spyOn(HTMLDivElement.prototype, 'removeEventListener')

    const { unmount } = render(<ChatPanel />)

    const scrollAdds = add.mock.calls.filter((c) => c[0] === 'scroll')
    expect(scrollAdds.length).toBeGreaterThan(0)
    // Take the most recent listener: the callback ref re-binds on remount.
    const handler = scrollAdds[scrollAdds.length - 1][1]

    unmount()

    expect(remove.mock.calls.some((c) => c[0] === 'scroll' && c[1] === handler)).toBe(true)
  })
})
