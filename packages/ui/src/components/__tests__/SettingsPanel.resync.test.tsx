// SettingsPanel draft re-sync.
//
// The panel edits a local draft, taken once at mount so host store updates do
// not fight the user's typing. That snapshot has to follow the host settings
// when they finish loading after the panel opened — otherwise Save writes the
// stale (often default) draft back over the freshly loaded configuration.

import { describe, it, expect, beforeEach } from 'vitest'
import { render, screen, act } from '@testing-library/react'
import { DEFAULT_SETTINGS } from '@openofficellm/shared'
import { SettingsPanel } from '../SettingsPanel'
import { useUiStore } from '../../store/uiStore'
import { useSettingsStore } from '../../store/settingsStore'
import { installFakeShell } from '../../test/fakeShell'

installFakeShell({ host: 'word' })

beforeEach(() => {
  useUiStore.setState({ settingsOpen: true })
  useSettingsStore.setState({
    settings: { ...DEFAULT_SETTINGS },
    loading: false,
    saving: false,
    error: null,
  })
})

describe('SettingsPanel draft', () => {
  it('adopts settings that finish loading after the panel opened', () => {
    render(<SettingsPanel />)
    const stepCap = screen.getByLabelText('Step cap') as HTMLInputElement
    expect(stepCap.value).toBe(String(DEFAULT_SETTINGS.agenticStepCap))

    // A load starts, returns a different host value, then completes.
    act(() => {
      useSettingsStore.setState({
        settings: { ...DEFAULT_SETTINGS, agenticStepCap: 55 },
        loading: true,
      })
    })
    act(() => {
      useSettingsStore.setState({ loading: false })
    })

    // The draft followed the loaded value; Save would not overwrite it with 30.
    expect((screen.getByLabelText('Step cap') as HTMLInputElement).value).toBe('55')
  })
})
