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

function settings(): Settings {
  return {
    ...DEFAULT_SETTINGS,
    defaultContext: { word: 'document', excel: 'range', powerpoint: 'slide', browser: 'page' },
  }
}

beforeEach(() => {
  installFakeShell({ host: 'browser', adapter: null })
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
      powerpoint: 'slide',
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

describe('ContextChips in PowerPoint', () => {
  beforeEach(() => {
    installFakeShell({ host: 'powerpoint', adapter: null })
  })

  it('offers the PowerPoint scopes with slide/deck wording', () => {
    render(<ContextChips />)
    const select = screen.getByLabelText('What the assistant can read') as HTMLSelectElement
    expect(Array.from(select.options).map((o) => o.value)).toEqual([
      'none',
      'selection',
      'slide',
      'presentation',
    ])
    expect(Array.from(select.options).map((o) => o.textContent)).toEqual([
      'Nothing',
      'Selection',
      'Current slide',
      'Whole deck',
    ])
  })

  it("writes a scope change into PowerPoint's slot, not Word's", () => {
    const save = vi.fn(async (next: Settings) => next)
    useSettingsStore.setState({ save })

    render(<ContextChips />)
    fireEvent.change(screen.getByLabelText('What the assistant can read'), {
      target: { value: 'presentation' },
    })

    expect(save.mock.calls[0][0].defaultContext).toEqual({
      word: 'document',
      excel: 'range',
      powerpoint: 'presentation',
      browser: 'page',
    })
  })
})
