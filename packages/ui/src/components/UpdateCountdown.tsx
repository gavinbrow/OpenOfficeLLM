import { useUiStore } from '../store/uiStore'
import { CloseIcon } from './icons'

/**
 * The floating update status pill.
 *
 * It sits at `bottom-16` rather than `bottom-3`: the toast stack is anchored
 * at bottom-3/right-3, so the old shared position made the two overlap (B24).
 * The toast component is deliberately left alone; only this pill moves.
 */
export function UpdateCountdown() {
  const updateCountdown = useUiStore((s) => s.updateCountdown)
  const updatePhase = useUiStore((s) => s.updatePhase)
  const updateError = useUiStore((s) => s.updateError)
  const latestVersion = useUiStore((s) => s.latestVersion)
  const cancelUpdateCountdown = useUiStore((s) => s.cancelUpdateCountdown)
  const dismissUpdateFailure = useUiStore((s) => s.dismissUpdateFailure)
  const applyUpdateNow = useUiStore((s) => s.applyUpdateNow)

  const versionLabel = latestVersion ? `v${latestVersion}` : 'the new version'
  const visible =
    updateCountdown !== null ||
    updatePhase === 'applying' ||
    updatePhase === 'restarting' ||
    updatePhase === 'failed'
  if (!visible) return null

  let message: string
  if (updateCountdown !== null) {
    message = `Updating to ${versionLabel} — restarting in ${updateCountdown}…`
  } else if (updatePhase === 'applying') {
    message = `Installing ${versionLabel}…`
  } else if (updatePhase === 'restarting') {
    message = `Restarting to ${versionLabel}… the pane will reload when the host is back.`
  } else {
    message = `Update to ${versionLabel} failed: ${updateError ?? 'unknown error'}`
  }

  return (
    <div
      className="fixed bottom-16 right-3 z-50 flex max-w-[20rem] items-start gap-2 rounded-lg bg-surface-inverse px-3 py-2 text-xs text-fg-inverse shadow-pop"
      role={updatePhase === 'failed' ? 'alert' : 'status'}
    >
      <span className="flex-1">{message}</span>
      {updateCountdown !== null && (
        <button
          type="button"
          className="icon-btn h-4 w-4 shrink-0"
          onClick={cancelUpdateCountdown}
          aria-label="Cancel update"
        >
          <CloseIcon size={10} />
        </button>
      )}
      {updateCountdown === null && updatePhase === 'failed' && (
        <>
          <button
            type="button"
            className="shrink-0 underline"
            onClick={() => void applyUpdateNow()}
          >
            Retry
          </button>
          <button
            type="button"
            className="icon-btn h-4 w-4 shrink-0"
            onClick={dismissUpdateFailure}
            aria-label="Dismiss update error"
          >
            <CloseIcon size={10} />
          </button>
        </>
      )}
    </div>
  )
}
