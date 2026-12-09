import { describe, it, expect, vi, beforeEach } from 'vitest'
import { render, screen } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { UpdateBadge } from '../UpdateBadge'
import { UpdateCountdown } from '../UpdateCountdown'
import { useUiStore } from '../../store/uiStore'

beforeEach(() => {
  useUiStore.setState({
    updateAvailable: true,
    latestVersion: '0.2.0',
    updateCountdown: null,
    updatePhase: 'idle',
    updateError: null,
  })
})

describe('UpdateBadge', () => {
  it('offers a Skip this version action that calls the host-backed skip', async () => {
    const skip = vi.fn()
    useUiStore.setState({ skipAvailableUpdate: skip })
    render(<UpdateBadge />)

    await userEvent.setup().click(screen.getByRole('button', { name: /skip version 0\.2\.0/i }))
    expect(skip).toHaveBeenCalledTimes(1)
  })

  it('keeps the download button wired to the countdown', async () => {
    const start = vi.fn()
    useUiStore.setState({ startUpdateCountdown: start })
    render(<UpdateBadge />)

    await userEvent.setup().click(screen.getByRole('button', { name: /update to v0\.2\.0/i }))
    expect(start).toHaveBeenCalledTimes(1)
  })

  it('shows a restarting status instead of vanishing while the host restarts', () => {
    useUiStore.setState({ updatePhase: 'restarting' })
    render(<UpdateBadge />)
    expect(screen.getByRole('status')).toHaveTextContent('Restarting…')
  })
})

describe('UpdateCountdown', () => {
  it('renders above the toast stack instead of on top of it', () => {
    useUiStore.setState({ updateCountdown: 3 })
    const { container } = render(<UpdateCountdown />)
    const pill = container.firstElementChild as HTMLElement
    expect(pill.className).toContain('bottom-16')
    expect(pill.className).not.toMatch(/\bbottom-3\b/)
  })

  it('shows the restarting state with an explanation', () => {
    useUiStore.setState({ updatePhase: 'restarting' })
    render(<UpdateCountdown />)
    expect(screen.getByRole('status')).toHaveTextContent(/reload when the host is back/)
  })

  it('surfaces a failed update with retry and dismiss', async () => {
    const retry = vi.fn()
    const dismiss = vi.fn()
    useUiStore.setState({
      updatePhase: 'failed',
      updateError: 'Download failed',
      applyUpdateNow: retry,
      dismissUpdateFailure: dismiss,
    })
    render(<UpdateCountdown />)

    expect(screen.getByRole('alert')).toHaveTextContent('Download failed')
    const user = userEvent.setup()
    await user.click(screen.getByRole('button', { name: /retry/i }))
    expect(retry).toHaveBeenCalledTimes(1)
    await user.click(screen.getByRole('button', { name: /dismiss update error/i }))
    expect(dismiss).toHaveBeenCalledTimes(1)
  })
})
