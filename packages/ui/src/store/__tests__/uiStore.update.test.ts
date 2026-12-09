import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'

vi.mock('../../api/client', () => ({
  applyUpdate: vi.fn(),
  getHealth: vi.fn(),
  skipUpdate: vi.fn(),
}))

import {
  useUiStore,
  setUpdateReloader,
  resetUpdateReloader,
  setUpdateRestartTimingForTests,
} from '../uiStore'
import { applyUpdate, getHealth, skipUpdate } from '../../api/client'

function health(version: string, status: 'ok' | 'degraded' = 'ok') {
  return { status, version, port: 7317, uptimeSeconds: 1 }
}

function resetStore(): void {
  useUiStore.getState().cancelUpdateCountdown()
  useUiStore.setState({
    serviceVersion: '0.1.5',
    updateAvailable: true,
    latestVersion: '0.2.0',
    updateCountdown: null,
    updatePhase: 'idle',
    updateError: null,
    toasts: [],
  })
}

beforeEach(() => {
  resetStore()
  vi.clearAllMocks()
  setUpdateRestartTimingForTests({ intervalMs: 1, timeoutMs: 50 })
})

afterEach(() => {
  resetUpdateReloader()
  useUiStore.getState().cancelUpdateCountdown()
  vi.restoreAllMocks()
})

describe('applyUpdateNow', () => {
  it('waits for the new version, then reloads the pane', async () => {
    vi.mocked(applyUpdate).mockResolvedValue({ ok: true })
    vi.mocked(getHealth).mockResolvedValue(health('0.2.0'))
    const reload = vi.fn()
    setUpdateReloader(reload)

    await useUiStore.getState().applyUpdateNow()

    expect(applyUpdate).toHaveBeenCalledTimes(1)
    expect(reload).toHaveBeenCalledTimes(1)
    const state = useUiStore.getState()
    expect(state.updatePhase).toBe('restarting')
    expect(state.updateAvailable).toBe(false)
    expect(state.updateError).toBeNull()
  })

  it('ignores the still-running old host and polls until the new one answers', async () => {
    vi.mocked(applyUpdate).mockResolvedValue({ ok: true })
    vi.mocked(getHealth)
      .mockResolvedValueOnce(health('0.1.5'))
      .mockRejectedValueOnce(new Error('ECONNREFUSED'))
      .mockResolvedValueOnce(health('0.2.0'))
    const reload = vi.fn()
    setUpdateReloader(reload)

    await useUiStore.getState().applyUpdateNow()

    expect(getHealth).toHaveBeenCalledTimes(3)
    expect(reload).toHaveBeenCalledTimes(1)
  })

  it('surfaces {ok:false} as an error toast and failed state', async () => {
    vi.mocked(applyUpdate).mockResolvedValue({ ok: false, message: 'Download failed' })
    const reload = vi.fn()
    setUpdateReloader(reload)

    await useUiStore.getState().applyUpdateNow()

    const state = useUiStore.getState()
    expect(reload).not.toHaveBeenCalled()
    expect(state.updatePhase).toBe('failed')
    expect(state.updateError).toBe('Download failed')
    expect(
      state.toasts.some((t) => t.kind === 'error' && t.message.includes('Download failed')),
    ).toBe(true)
  })

  it('surfaces a thrown applyUpdate error instead of swallowing it', async () => {
    vi.mocked(applyUpdate).mockRejectedValue(new Error('network down'))

    await useUiStore.getState().applyUpdateNow()

    const state = useUiStore.getState()
    expect(state.updatePhase).toBe('failed')
    expect(state.updateError).toBe('network down')
    expect(state.toasts.some((t) => t.kind === 'error' && t.message.includes('network down'))).toBe(
      true,
    )
  })

  it('reports when the host never comes back with the new version', async () => {
    vi.mocked(applyUpdate).mockResolvedValue({ ok: true })
    vi.mocked(getHealth).mockResolvedValue(health('0.1.5'))
    setUpdateRestartTimingForTests({ intervalMs: 1, timeoutMs: 10 })
    const reload = vi.fn()
    setUpdateReloader(reload)

    await useUiStore.getState().applyUpdateNow()

    expect(reload).not.toHaveBeenCalled()
    expect(useUiStore.getState().updatePhase).toBe('failed')
    expect(useUiStore.getState().updateError).toMatch(/did not come back/)
  })

  it('does not start a second apply while one is in flight', async () => {
    let release: (v: { ok: boolean }) => void = () => {}
    vi.mocked(applyUpdate).mockReturnValue(
      new Promise((resolve) => {
        release = resolve
      }),
    )
    vi.mocked(getHealth).mockResolvedValue(health('0.2.0'))
    setUpdateReloader(vi.fn())

    const first = useUiStore.getState().applyUpdateNow()
    await useUiStore.getState().applyUpdateNow()
    expect(applyUpdate).toHaveBeenCalledTimes(1)
    release({ ok: true })
    await first
  })
})

describe('skipAvailableUpdate', () => {
  it('persists the skip on the host and hides the badge', async () => {
    vi.mocked(skipUpdate).mockResolvedValue(undefined)

    await useUiStore.getState().skipAvailableUpdate()

    expect(skipUpdate).toHaveBeenCalledWith('0.2.0')
    const state = useUiStore.getState()
    expect(state.updateAvailable).toBe(false)
    expect(state.updatePhase).toBe('idle')
    expect(state.toasts.some((t) => t.kind === 'info' && t.message.includes('0.2.0'))).toBe(true)
  })

  it('keeps the badge and toasts when the host rejects the skip', async () => {
    vi.mocked(skipUpdate).mockRejectedValue(new Error('forbidden'))

    await useUiStore.getState().skipAvailableUpdate()

    expect(useUiStore.getState().updateAvailable).toBe(true)
    expect(
      useUiStore
        .getState()
        .toasts.some((t) => t.kind === 'error' && t.message.includes('forbidden')),
    ).toBe(true)
  })
})

describe('tickUpdateCountdown', () => {
  it('decrements while the countdown runs', () => {
    useUiStore.setState({ updateCountdown: 4 })
    useUiStore.getState().tickUpdateCountdown()
    expect(useUiStore.getState().updateCountdown).toBe(3)
  })

  it('applies the update at zero instead of discarding the result', () => {
    const apply = vi.fn()
    useUiStore.setState({ updateCountdown: 1, applyUpdateNow: apply })
    useUiStore.getState().tickUpdateCountdown()
    expect(useUiStore.getState().updateCountdown).toBeNull()
    expect(apply).toHaveBeenCalledTimes(1)
  })
})
