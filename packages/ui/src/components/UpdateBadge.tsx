import { useUiStore } from '../store/uiStore'
import { DownloadIcon } from './icons'

export function UpdateBadge() {
  const updateAvailable = useUiStore((s) => s.updateAvailable)
  const latestVersion = useUiStore((s) => s.latestVersion)
  const updateCountdown = useUiStore((s) => s.updateCountdown)
  const updatePhase = useUiStore((s) => s.updatePhase)
  const updateError = useUiStore((s) => s.updateError)
  const startUpdateCountdown = useUiStore((s) => s.startUpdateCountdown)
  const skipAvailableUpdate = useUiStore((s) => s.skipAvailableUpdate)

  // The pane dies with the host for a moment during an update. Keep a visible
  // status in the header so the disappearance of the badge is explained.
  if (updatePhase === 'applying' || updatePhase === 'restarting') {
    return (
      <span className="px-1 text-[11px] text-fg-muted" role="status">
        {updatePhase === 'applying' ? 'Updating…' : 'Restarting…'}
      </span>
    )
  }

  if (!updateAvailable || updateCountdown !== null) return null

  const versionLabel = latestVersion ? `v${latestVersion}` : 'the new version'
  const title = updateError
    ? `Update to ${versionLabel} failed: ${updateError}`
    : `Update to ${versionLabel}`

  return (
    <div className="flex items-center">
      <button
        type="button"
        className="btn btn-ghost h-8 w-8 text-accent"
        onClick={startUpdateCountdown}
        aria-label={`Update to ${versionLabel}`}
        title={title}
      >
        <DownloadIcon size={16} />
      </button>
      <button
        type="button"
        className="btn btn-ghost h-8 px-1.5 text-[11px] text-fg-muted"
        onClick={() => void skipAvailableUpdate()}
        aria-label={`Skip version ${latestVersion ?? ''}`}
        title={`Skip ${versionLabel}`}
      >
        Skip
      </button>
    </div>
  )
}
