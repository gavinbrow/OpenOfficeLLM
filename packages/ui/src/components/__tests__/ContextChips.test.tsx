// The scope picker must write into the current host's slot.
//
// The old implementation was a binary ternary — Excel or Word — so opening the
// pane in a browser (or, later, PowerPoint) and changing the scope silently
// overwrote Word's default and left the host's own value untouched.

import { describe, it, expect, beforeEach, vi } from 'vitest'
import { render, screen, fireEvent } from '@testing-library/react'
import { DEFAULT_SETTINGS, type Settings } from '@openofficellm/shared'
import { ContextChips } from '../ContextChips'
import { useSettingsStore } from '../../store/settingsStore'
import { useContextStore } from '../../store/contextStore'
import { installFakeShell } from '../../test/fakeShell'

installFakeShell({ host: 'browser', adapter: null })

function settings(): Settings {
  return {
    ...DEFAULT_SETTINGS,
    defaultContext: { word: 'document', excel: 'range', browser: 'page' },
  }
}

beforeEach(() => {
  useContextStore.setState({ items: [] })
  useSettingsStore.setState({ settings: settings(), saving: false, error: null })
})

describe('ContextChips scope picker', () => {
  it("writes a browser scope change into the browser slot, not Word's", () => {
    const save = vi.fn(async (next: Settings) => next)
    useSettingsStore.setState({ save })

    render(<ContextChips />)
    fireEvent.change(screen.getByLabelText('What the assistant can read'), {
      target: { value: 'selection' },
    })

    expect(save).toHaveBeenCalledTimes(1)
    expect(save.mock.calls[0][0].defaultContext).toEqual({
      word: 'document',
      excel: 'range',
      browser: 'selection',
    })
  })

  it('offers the browser scopes', () => {
    render(<ContextChips />)
    const select = screen.getByLabelText('What the assistant can read')
    expect(Array.from((select as HTMLSelectElement).options).map((o) => o.value)).toEqual([
      'none',
      'selection',
      'page',
    ])
  })
})
