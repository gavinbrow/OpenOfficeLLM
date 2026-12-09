// Bootstrap recovery after the host comes back.
//
// The pane's initial load runs once. ServiceDownScreen polls health and flips
// `serviceDown` back to false when the host returns, but nothing re-ran the
// loads — the pane resumed with an empty model list ("No models found") and
// stale update state until the add-in was reopened.

import { describe, it, expect, beforeEach, vi } from 'vitest'
import { render, act, waitFor } from '@testing-library/react'
import type { HealthResponse } from '@openofficellm/shared'

vi.mock('../../api/client', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../api/client')>()
  return { ...actual, getHealth: vi.fn() }
})

import { getHealth } from '../../api/client'
import { App } from '../../App'
import { useUiStore } from '../../store/uiStore'
import { useModelsStore } from '../../store/modelsStore'
import { useSettingsStore } from '../../store/settingsStore'
import { installFakeShell } from '../../test/fakeShell'

installFakeShell({ host: 'word' })

const health = (over: Partial<HealthResponse> = {}): HealthResponse => ({
  status: 'ok',
  version: '1.0.0',
  port: 7320,
  uptimeSeconds: 10,
  updateAvailable: false,
  ...over,
})

beforeEach(() => {
  useUiStore.setState({
    serviceDown: false,
    serviceVersion: null,
    updateAvailable: false,
    latestVersion: null,
    settingsOpen: false,
    toasts: [],
  })
  useModelsStore.setState({ models: [], selectedModelId: null, loading: false, error: null })
  useSettingsStore.setState({ loading: false, saving: false, error: null })
  vi.mocked(getHealth).mockReset()
})

describe('App bootstrap recovery', () => {
  it('reloads models and update state when the service comes back', async () => {
    let status: HealthResponse = health()
    vi.mocked(getHealth).mockImplementation(async () => status)

    const loadModels = vi.fn().mockResolvedValue(undefined)
    const loadSettings = vi.fn().mockResolvedValue(undefined)
    useModelsStore.setState({ load: loadModels as never })
    useSettingsStore.setState({ load: loadSettings as never })

    render(<App />)

    // Initial bootstrap.
    await waitFor(() => expect(loadModels).toHaveBeenCalled())
    expect(loadSettings).toHaveBeenCalled()
    loadModels.mockClear()
    loadSettings.mockClear()

    // Host goes away, then comes back with an update published meanwhile.
    status = health({ version: '1.1.0', updateAvailable: true, latestVersion: '9.9.9' })
    act(() => {
      useUiStore.getState().setServiceDown(true)
    })

    // ServiceDownScreen's poll sees the host, flips serviceDown false, and App
    // must re-run the loads it skipped while down.
    await waitFor(() => expect(useUiStore.getState().serviceDown).toBe(false))
    await waitFor(() => expect(loadModels).toHaveBeenCalled())
    expect(loadSettings).toHaveBeenCalled()
    await waitFor(() => expect(useUiStore.getState().updateAvailable).toBe(true))
    expect(useUiStore.getState().latestVersion).toBe('9.9.9')
    expect(useUiStore.getState().serviceVersion).toBe('1.1.0')
  })
})
