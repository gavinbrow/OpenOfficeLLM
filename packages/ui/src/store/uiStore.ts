// UI store: theme, sidebar/settings visibility, service-down state, toasts.

import { create } from 'zustand'
import { applyUpdate, getHealth, skipUpdate } from '../api/client'
import { loadPersisted, savePersisted } from './persist'

export type Theme = 'light' | 'dark' | 'office'

/** Where the update flow is in its lifecycle. `restarting` means the helper
 *  accepted the update and the pane is polling the host until the new version
 *  answers. */
export type UpdatePhase = 'idle' | 'applying' | 'restarting' | 'failed'

export interface Toast {
  id: number
  kind: 'info' | 'success' | 'error' | 'warn'
  message: string
  timeoutMs?: number
}

export interface UiState {
  theme: Theme
  sidebarOpen: boolean
  settingsOpen: boolean
  serviceDown: boolean
  serviceVersion: string | null
  updateAvailable: boolean
  latestVersion: string | null
  updateCountdown: number | null
  updatePhase: UpdatePhase
  updateError: string | null
  toasts: Toast[]
  /** Incremented to signal "open the model selector" — ModelSelector watches
   *  this and opens itself when the value changes. Decouples error recovery
   *  from the selector's internal open state. */
  modelSelectorHint: number
  setTheme: (t: Theme) => void
  toggleSidebar: () => void
  setSidebarOpen: (open: boolean) => void
  openSettings: () => void
  closeSettings: () => void
  setServiceDown: (down: boolean, version?: string | null) => void
  setUpdateAvailable: (available: boolean, version: string | null) => void
  startUpdateCountdown: () => void
  cancelUpdateCountdown: () => void
  tickUpdateCountdown: () => void
  /** Apply the staged update, surface failures, and poll until the new host
   *  version answers before reloading the pane. */
  applyUpdateNow: () => Promise<void>
  /** Persist "skip this version" on the host and hide the badge. */
  skipAvailableUpdate: () => Promise<void>
  /** Clear a failed update state so the badge/pill stop showing the error. */
  dismissUpdateFailure: () => void
  toast: (t: Omit<Toast, 'id'>) => void
  dismissToast: (id: number) => void
  openModelSelectorHint: () => void
}

let countdownInterval: ReturnType<typeof setInterval> | null = null

/** How often to ask /api/health whether the restarted host is back. */
let restartPollMs = 1500
/** Give up on the restart after two minutes and tell the user to reopen. */
let restartTimeoutMs = 120_000

const defaultReload = (): void => {
  if (typeof window !== 'undefined') window.location.reload()
}
let reloadPane: () => void = defaultReload

/** Test seam: avoid a real jsdom navigation. */
export function setUpdateReloader(fn: () => void): void {
  reloadPane = fn
}

/** Test seam: restore the real reload behaviour. */
export function resetUpdateReloader(): void {
  reloadPane = defaultReload
}

/** Test seam: shorten the restart poll loop. */
export function setUpdateRestartTimingForTests(opts: {
  intervalMs?: number
  timeoutMs?: number
}): void {
  if (opts.intervalMs !== undefined) restartPollMs = opts.intervalMs
  if (opts.timeoutMs !== undefined) restartTimeoutMs = opts.timeoutMs
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms))
}

function messageOf(e: unknown): string {
  return e instanceof Error ? e.message : String(e)
}

function reportUpdateFailure(message: string): void {
  useUiStore.setState({ updatePhase: 'failed', updateError: message })
  useUiStore.getState().toast({
    kind: 'error',
    message: `Update failed: ${message}`,
    timeoutMs: 10_000,
  })
}

const NOT_BACK_MESSAGE = 'The host did not come back after updating. Quit and reopen the app.'

/**
 * Poll /api/health until the restarted host reports the target version, then
 * reload the pane so it picks up a fresh auth token. The old host may still
 * answer for a second after apply, so a single successful probe is not proof
 * that the swap happened.
 */
async function waitForRestart(targetVersion: string | null, previousVersion: string | null) {
  const started = Date.now()
  for (;;) {
    try {
      const health = await getHealth()
      if (health.status === 'ok' || health.status === 'degraded') {
        const isNew = targetVersion
          ? health.version === targetVersion
          : previousVersion
            ? health.version !== previousVersion
            : true
        if (isNew) {
          reloadPane()
          return
        }
      }
    } catch {
      // The host is down while the helper swaps files; keep polling.
    }
    if (Date.now() - started >= restartTimeoutMs) {
      reportUpdateFailure(NOT_BACK_MESSAGE)
      return
    }
    await delay(restartPollMs)
  }
}

let toastId = 0

export const useUiStore = create<UiState>((set) => ({
  theme: loadPersisted<Theme>('ui.theme', 'office'),
  sidebarOpen: loadPersisted<boolean>('ui.sidebarOpen', false),
  settingsOpen: false,
  serviceDown: false,
  serviceVersion: null,
  updateAvailable: false,
  latestVersion: null,
  updateCountdown: null,
  updatePhase: 'idle',
  updateError: null,
  toasts: [],
  modelSelectorHint: 0,
  setTheme: (t) => {
    savePersisted('ui.theme', t)
    set({ theme: t })
  },
  toggleSidebar: () =>
    set((s) => {
      const next = !s.sidebarOpen
      savePersisted('ui.sidebarOpen', next)
      return { sidebarOpen: next }
    }),
  setSidebarOpen: (open) => {
    savePersisted('ui.sidebarOpen', open)
    set({ sidebarOpen: open })
  },
  openSettings: () => set({ settingsOpen: true }),
  closeSettings: () => set({ settingsOpen: false }),
  setServiceDown: (down, version = null) => set({ serviceDown: down, serviceVersion: version }),
  setUpdateAvailable: (available, version) =>
    set({ updateAvailable: available, latestVersion: version }),
  startUpdateCountdown: () => {
    if (countdownInterval) clearInterval(countdownInterval)
    set({ updateCountdown: 5 })
    countdownInterval = setInterval(() => {
      useUiStore.getState().tickUpdateCountdown()
    }, 1000)
  },
  cancelUpdateCountdown: () => {
    if (countdownInterval) {
      clearInterval(countdownInterval)
      countdownInterval = null
    }
    set({ updateCountdown: null })
  },
  tickUpdateCountdown: () => {
    const current = useUiStore.getState().updateCountdown
    if (current === null) return
    if (current <= 1) {
      if (countdownInterval) {
        clearInterval(countdownInterval)
        countdownInterval = null
      }
      set({ updateCountdown: null })
      // applyUpdateNow() surfaces failure as a toast + error state; the old
      // `void applyUpdate().catch(() => {})` discarded both the {ok:false}
      // result and thrown errors, so the banner just vanished with no reason.
      void useUiStore.getState().applyUpdateNow()
      return
    }
    set({ updateCountdown: current - 1 })
  },
  applyUpdateNow: async () => {
    const { latestVersion, serviceVersion, updatePhase } = useUiStore.getState()
    if (updatePhase === 'applying' || updatePhase === 'restarting') return
    set({ updatePhase: 'applying', updateError: null })
    try {
      const result = await applyUpdate()
      if (!result.ok) {
        reportUpdateFailure(result.message || 'The host could not start the update.')
        return
      }
      set({ updatePhase: 'restarting', updateError: null, updateAvailable: false })
      await waitForRestart(latestVersion, serviceVersion)
    } catch (e) {
      reportUpdateFailure(messageOf(e))
    }
  },
  skipAvailableUpdate: async () => {
    const version = useUiStore.getState().latestVersion
    if (!version) return
    try {
      await skipUpdate(version)
      set({ updateAvailable: false, updatePhase: 'idle', updateError: null })
      useUiStore.getState().toast({
        kind: 'info',
        message: `Skipped v${version}. You can still update from Settings or the next release.`,
      })
    } catch (e) {
      useUiStore.getState().toast({
        kind: 'error',
        message: `Could not skip v${version}: ${messageOf(e)}`,
      })
    }
  },
  dismissUpdateFailure: () => set({ updatePhase: 'idle', updateError: null }),
  toast: (t) => {
    const id = ++toastId
    set((s) => ({ toasts: [...s.toasts, { ...t, id }] }))
    const ttl = t.timeoutMs ?? 5000
    if (ttl > 0) setTimeout(() => dismissById(id), ttl)
  },
  dismissToast: (id) => dismissById(id),
  openModelSelectorHint: () => set((s) => ({ modelSelectorHint: s.modelSelectorHint + 1 })),
}))

function dismissById(id: number) {
  useUiStore.setState((s) => ({ toasts: s.toasts.filter((t) => t.id !== id) }))
}
