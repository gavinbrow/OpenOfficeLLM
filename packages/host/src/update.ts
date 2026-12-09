import fs from 'node:fs'
import path from 'node:path'
import process from 'node:process'
import * as childProcess from 'node:child_process'
import {
  HOST_VERSION,
  UPDATE_FEED,
  ensureDirs,
  resolveAppDir,
  resolveUpdateStatePath,
  resolveUpdateStagingDir,
} from './paths.js'
import { logger } from './logging.js'
import type { UpdateCheckResponse, UpdateApplyResponse } from '@openofficellm/shared'

interface UpdateState {
  lastCheckedAt: string | null
  latestVersion: string | null
  downloadUrl: string | null
  publishedAt: string | null
  releaseNotes: string | null
  skippedVersion: string | null
}

export const CHECK_INTERVAL_MS = 6 * 60 * 60 * 1000
const RELEASE_NOTES_MAX = 500

function defaultState(): UpdateState {
  return {
    lastCheckedAt: null,
    latestVersion: null,
    downloadUrl: null,
    publishedAt: null,
    releaseNotes: null,
    skippedVersion: null,
  }
}

function readState(): UpdateState {
  const p = resolveUpdateStatePath()
  try {
    const raw = fs.readFileSync(p, 'utf8').trim()
    if (!raw) return defaultState()
    const parsed = JSON.parse(raw) as Partial<UpdateState>
    return { ...defaultState(), ...parsed }
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return defaultState()
    logger.warn({ msg: 'update state unreadable, starting fresh', error: String(e) })
    return defaultState()
  }
}

function writeState(state: UpdateState): void {
  ensureDirs()
  const p = resolveUpdateStatePath()
  const tmp = p + '.tmp.' + process.pid
  fs.writeFileSync(tmp, JSON.stringify(state, null, 2), { encoding: 'utf8', mode: 0o600 })
  try {
    fs.renameSync(tmp, p)
  } catch (e) {
    try {
      fs.copyFileSync(tmp, p)
      fs.unlinkSync(tmp)
    } catch {
      try {
        fs.unlinkSync(tmp)
      } catch {
        // ignore
      }
      throw e
    }
  }
}

interface ParsedVersion {
  /** Numeric major/minor/patch components, zero-padded implicitly at compare. */
  core: number[]
  /** Dot-separated prerelease identifiers; empty for a release version. */
  prerelease: string[]
}

function parseVersion(value: string): ParsedVersion {
  const trimmed = value.trim().replace(/^v/i, '')
  const withoutBuild = trimmed.split('+')[0]
  const dash = withoutBuild.indexOf('-')
  const corePart = dash === -1 ? withoutBuild : withoutBuild.slice(0, dash)
  const prereleasePart = dash === -1 ? '' : withoutBuild.slice(dash + 1)
  return {
    core: corePart.split('.').map((n) => {
      const parsed = Number.parseInt(n, 10)
      return Number.isFinite(parsed) ? parsed : 0
    }),
    prerelease: prereleasePart ? prereleasePart.split('.') : [],
  }
}

/**
 * Semver-ish ordering for release tags.
 *
 * The previous implementation mapped every component through `Number(n) || 0`,
 * so `0.2.0-beta.2` parsed as [0, 0, 0] and compared as *older* than anything —
 * but a prerelease that follows a release (`0.2.0-beta.2` vs `0.2.0`) or has a
 * numeric suffix compared incorrectly. This follows semver 11.3/11.4: a
 * prerelease sorts before its release, numeric identifiers compare numerically,
 * numeric identifiers sort below alphanumeric ones, and build metadata is
 * ignored.
 */
export function compareVersions(a: string, b: string): number {
  const pa = parseVersion(a)
  const pb = parseVersion(b)
  const len = Math.max(pa.core.length, pb.core.length)
  for (let i = 0; i < len; i++) {
    const da = pa.core[i] ?? 0
    const db = pb.core[i] ?? 0
    if (da > db) return 1
    if (da < db) return -1
  }

  // A version with no prerelease outranks one that has it.
  if (pa.prerelease.length === 0 || pb.prerelease.length === 0) {
    if (pa.prerelease.length === pb.prerelease.length) return 0
    return pa.prerelease.length === 0 ? 1 : -1
  }

  const preLen = Math.max(pa.prerelease.length, pb.prerelease.length)
  for (let i = 0; i < preLen; i++) {
    const ia = pa.prerelease[i]
    const ib = pb.prerelease[i]
    if (ia === undefined) return -1
    if (ib === undefined) return 1
    const na = /^\d+$/.test(ia)
    const nb = /^\d+$/.test(ib)
    if (na && nb) {
      const da = Number(ia)
      const db = Number(ib)
      if (da > db) return 1
      if (da < db) return -1
      continue
    }
    // Numeric identifiers always have lower precedence than alphanumeric ones.
    if (na !== nb) return na ? -1 : 1
    if (ia > ib) return 1
    if (ia < ib) return -1
  }
  return 0
}

export interface GitHubAsset {
  name: string
  browser_download_url: string
}

interface GitHubRelease {
  tag_name: string
  published_at?: string
  body?: string
  assets?: GitHubAsset[]
}

/**
 * Exact artifact names the release workflow produces (see release.yml and
 * scripts/build-*.mjs): `OpenOfficeLLM-<version>-macOS.zip` and
 * `OpenOfficeLLM-<version>-win.zip`.
 *
 * The old `/win/i` test also matched "darwin", so a macOS install could pick
 * the Windows payload (and vice versa). Match the full name in the platform's
 * own path dialect, anchored at both ends.
 */
const MACOS_ASSET = /^OpenOfficeLLM-.+-macOS\.zip$/
const WINDOWS_ASSET = /^OpenOfficeLLM-.+-win\.zip$/

export function matchAsset(
  assets: GitHubAsset[],
  platform: NodeJS.Platform = process.platform,
): string | null {
  const pattern = platform === 'darwin' ? MACOS_ASSET : platform === 'win32' ? WINDOWS_ASSET : null
  if (!pattern) return null
  for (const a of assets) {
    if (pattern.test(a.name)) return a.browser_download_url
  }
  return null
}

export async function checkForUpdate(force?: boolean): Promise<UpdateCheckResponse> {
  const state = readState()

  if (!force && state.lastCheckedAt && state.latestVersion) {
    const age = Date.now() - new Date(state.lastCheckedAt).getTime()
    if (age < CHECK_INTERVAL_MS) {
      const updateAvailable =
        compareVersions(state.latestVersion, HOST_VERSION) > 0 &&
        state.latestVersion !== state.skippedVersion
      return {
        updateAvailable,
        currentVersion: HOST_VERSION,
        latestVersion: state.latestVersion,
        publishedAt: state.publishedAt ?? undefined,
        releaseNotes: state.releaseNotes ?? undefined,
      }
    }
  }

  const url = `https://api.github.com/repos/${UPDATE_FEED.owner}/${UPDATE_FEED.repo}/releases/latest`
  const headers = {
    Accept: 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
    'User-Agent': 'OpenOfficeLLM-Host',
  }

  try {
    const ctrl = new AbortController()
    const timer = setTimeout(() => ctrl.abort(), 10_000)
    let res: Response
    try {
      res = await fetch(url, { headers, signal: ctrl.signal })
    } finally {
      clearTimeout(timer)
    }
    if (!res.ok) {
      logger.warn({ msg: 'update check non-ok response', status: res.status })
      return { updateAvailable: false, currentVersion: HOST_VERSION, latestVersion: '' }
    }
    const release = (await res.json()) as GitHubRelease
    const tag = release.tag_name ?? ''
    const latest = tag.startsWith('v') ? tag.slice(1) : tag
    if (!latest) {
      return { updateAvailable: false, currentVersion: HOST_VERSION, latestVersion: '' }
    }
    const downloadUrl = release.assets ? matchAsset(release.assets) : null
    const publishedAt = release.published_at ?? null
    const releaseNotes = release.body ? release.body.slice(0, RELEASE_NOTES_MAX) : null

    const nextState: UpdateState = {
      lastCheckedAt: new Date().toISOString(),
      latestVersion: latest,
      downloadUrl,
      publishedAt,
      releaseNotes,
      skippedVersion: state.skippedVersion,
    }
    writeState(nextState)

    // The fresh path must honour a skip exactly like the cached path does;
    // otherwise the badge reappears as soon as the 6-hour cache expires.
    const updateAvailable =
      compareVersions(latest, HOST_VERSION) > 0 && latest !== state.skippedVersion
    return {
      updateAvailable,
      currentVersion: HOST_VERSION,
      latestVersion: latest,
      publishedAt: publishedAt ?? undefined,
      releaseNotes: releaseNotes ?? undefined,
    }
  } catch (e) {
    logger.warn({ msg: 'update check failed', error: String(e) })
    return { updateAvailable: false, currentVersion: HOST_VERSION, latestVersion: '' }
  }
}

export function getCachedUpdate(): UpdateCheckResponse | null {
  const state = readState()
  if (!state.latestVersion) return null
  if (state.latestVersion === state.skippedVersion) return null
  if (compareVersions(state.latestVersion, HOST_VERSION) <= 0) return null
  return {
    updateAvailable: true,
    currentVersion: HOST_VERSION,
    latestVersion: state.latestVersion,
    publishedAt: state.publishedAt ?? undefined,
    releaseNotes: state.releaseNotes ?? undefined,
  }
}

export function skipVersion(version: string): void {
  const state = readState()
  writeState({ ...state, skippedVersion: version })
}

/** Single-quote a value for a POSIX shell, escaping embedded quotes. */
function shQuote(value: string): string {
  return `'${value.replace(/'/g, "'\\''")}'`
}

/**
 * The .app bundle (or install directory) this process is running from, or
 * null when this is a development checkout.
 *
 * In-app updates replace the installed bundle on disk; running `node
 * dist/index.cjs` out of a checkout means there is nothing meaningful to
 * swap, and the helper would silently overwrite /Applications while the dev
 * host kept running. `platform` and `execPath` are parameters so the test
 * suite can exercise both shapes on any machine.
 */
export function resolveInstalledAppDir(
  execPath: string = process.execPath,
  platform: NodeJS.Platform = process.platform,
): string | null {
  if (platform === 'darwin') {
    // …/OpenOfficeLLM.app/Contents/MacOS/openofficellm-host
    const marker = '/Contents/MacOS/'
    const markerIndex = execPath.indexOf(marker)
    if (markerIndex <= 0) return null
    const bundle = execPath.slice(0, markerIndex)
    return bundle.toLowerCase().endsWith('.app') ? bundle : null
  }
  if (platform === 'win32') {
    // The installer places host.exe directly in the install directory.
    const base = path.win32.basename(execPath).toLowerCase()
    return base === 'host.exe' ? path.win32.dirname(execPath) : null
  }
  return null
}

/**
 * The macOS update helper.
 *
 * `launchctl bootout` must come BEFORE the swap. The LaunchAgent has
 * KeepAlive=true, so the moment the host exits launchd respawns the OLD
 * binary; a helper that swaps without booting the job out ends up with the
 * stale process serving the new web bundle while `open` only activates it.
 * The helper sleeps first so the HTTP response can flush, then boots the job
 * out (which also stops any respawn that happened during the sleep), swaps,
 * and bootstraps the LaunchAgent so the NEW binary starts.
 */
export function buildMacosHelper(appDir: string, errorLogPath: string): string {
  return `#!/bin/sh
# Auto-generated by OpenOfficeLLM host. Waits for the host to exit, then
# swaps the .app bundle and relaunches through launchd.
set -u
STAGING_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_DIR=${shQuote(appDir)}
ERROR_LOG=${shQuote(errorLogPath)}

log_error() {
  printf '%s %s\\n' "$(date '+%Y-%m-%dT%H:%M:%S%z')" "$*" >> "$ERROR_LOG" 2>/dev/null || true
}

cleanup() {
  # The helper itself lives here; POSIX lets a running script unlink itself,
  # and the error log lives outside staging so failures stay diagnosable.
  rm -rf "$STAGING_DIR"
}

fail() {
  log_error "$*"
  cleanup
  exit 1
}

# Give the host time to flush the /api/update/apply response and shut down
# (SSE close + MCP SIGKILL grace). launchd may respawn the old binary during
# this window; the bootout below is what stops it.
sleep 3

# Stop launchd resurrecting the OLD binary while we swap the bundle. This is
# the fix for the respawn race: KeepAlive=true starts the old binary the
# instant the host dies, so without bootout the swapped bundle is activated
# instead of executed. It must happen before the swap; after the sleep keeps
# the HTTP response from being cut off.
launchctl bootout "gui/$(id -u)/com.openofficellm.host" 2>/dev/null || true

# ditto, not unzip: the release zip is built with
# \`ditto -c -k --sequesterRsrc\`, which stores xattrs (and therefore the code
# signature) in a parallel __MACOSX tree. unzip drops them; see
# scripts/install-macos.sh.
EXTRACT_DIR="$STAGING_DIR/extracted"
rm -rf "$EXTRACT_DIR"
ditto -x -k "$STAGING_DIR/update.zip" "$EXTRACT_DIR" || fail "failed to extract update.zip"

SRC_APP="$EXTRACT_DIR/OpenOfficeLLM.app"
[ -d "$SRC_APP" ] || fail "update archive did not contain OpenOfficeLLM.app"

NEW_VERSION="$(cat "$SRC_APP/Contents/MacOS/version.txt" 2>/dev/null || true)"
[ -n "$NEW_VERSION" ] || fail "update archive has no Contents/MacOS/version.txt"

OLD_VERSION="$(cat "$APP_DIR/Contents/MacOS/version.txt" 2>/dev/null || true)"

# Replace wholesale rather than rsync-into: a synced directory keeps its own
# com.apple.quarantine xattr, so Gatekeeper would re-prompt on every update
# (the rationale is documented in scripts/install-macos.sh).
rm -rf "$APP_DIR" || fail "failed to remove old bundle at $APP_DIR"
ditto "$SRC_APP" "$APP_DIR" || fail "failed to install new bundle at $APP_DIR"

INSTALLED_VERSION="$(cat "$APP_DIR/Contents/MacOS/version.txt" 2>/dev/null || true)"
[ "$INSTALLED_VERSION" = "$NEW_VERSION" ] || fail "version.txt mismatch after swap (expected $NEW_VERSION, found $INSTALLED_VERSION)"
if [ -n "$OLD_VERSION" ] && [ "$INSTALLED_VERSION" = "$OLD_VERSION" ]; then
  fail "version.txt still reports $OLD_VERSION after swap"
fi

if ! codesign --verify --deep --strict "$APP_DIR" 2>>"$ERROR_LOG"; then
  codesign --force --deep --sign - "$APP_DIR" 2>>"$ERROR_LOG" || fail "failed to re-sign $APP_DIR"
fi

# Strip quarantine, or the update undoes the user's own Gatekeeper approval.
xattr -dr com.apple.quarantine "$APP_DIR" 2>/dev/null || true

# Relaunch through launchd when the LaunchAgent exists (it starts the NEW
# binary); otherwise fall back to \`open\` for a manual install.
PLIST="$HOME/Library/LaunchAgents/com.openofficellm.host.plist"
if [ -f "$PLIST" ]; then
  launchctl bootstrap "gui/$(id -u)" "$PLIST" || fail "failed to bootstrap LaunchAgent from $PLIST"
else
  open "$APP_DIR" || fail "failed to open $APP_DIR"
fi

cleanup
exit 0
`
}

/**
 * The Windows update helper.
 *
 * `timeout /t` refuses redirected stdin ("Input redirection is not
 * supported") and the helper is spawned with stdio ignored, so the old 3 s
 * wait was effectively zero while the host only SIGTERMs itself after 1 s.
 * `ping -n` is the redirect-safe delay. The retry loop below then waits for
 * the old host.exe to become unlockable before swapping, which is what
 * actually determines whether `move /y` succeeds.
 */
export function buildWindowsHelper(appDir: string, errorLogPath: string): string {
  return `@echo off
REM Auto-generated by OpenOfficeLLM host. Waits for the host to exit, then
REM swaps the binary and web bundle and relaunches.
setlocal EnableExtensions
set "STAGING_DIR=%~dp0"
set "APP_DIR=${appDir}"
set "ERROR_LOG=${errorLogPath}"
set "EXTRACT_DIR=%STAGING_DIR%extracted"

REM Redirect-safe delay: ping works with stdio ignored, timeout /t does not.
ping -n 4 127.0.0.1 >nul

if exist "%EXTRACT_DIR%" rd /s /q "%EXTRACT_DIR%" >nul 2>&1
powershell -NoProfile -Command "Expand-Archive -Force -Path '%STAGING_DIR%update.zip' -DestinationPath '%EXTRACT_DIR%'"
if errorlevel 1 (
  echo Failed to extract update zip>> "%ERROR_LOG%"
  goto :fail
)

REM Wait until the running host.exe can be moved aside. The host delays its
REM own SIGTERM by 1s and shutdown can outlast a fixed sleep, so retry for up
REM to ~60s instead of swapping into a locked file.
set /a WAIT_TRIES=0
:waitunlock
if not exist "%APP_DIR%\\host.exe" goto :swap
if exist "%APP_DIR%\\host.exe.old" del /f /q "%APP_DIR%\\host.exe.old" >nul 2>&1
move /y "%APP_DIR%\\host.exe" "%APP_DIR%\\host.exe.old" >nul 2>&1
if not errorlevel 1 goto :swap
set /a WAIT_TRIES+=1
if %WAIT_TRIES% GEQ 60 (
  echo Timed out waiting for host.exe to unlock>> "%ERROR_LOG%"
  goto :fail
)
ping -n 2 127.0.0.1 >nul
goto :waitunlock

:swap
move /y "%EXTRACT_DIR%\\host.exe" "%APP_DIR%\\host.exe" >> "%ERROR_LOG%" 2>&1
if errorlevel 1 (
  echo Failed to swap host.exe>> "%ERROR_LOG%"
  goto :fail
)
if exist "%APP_DIR%\\host.exe.old" del /f /q "%APP_DIR%\\host.exe.old" >nul 2>&1

if exist "%EXTRACT_DIR%\\web" (
  if exist "%APP_DIR%\\web" rmdir /s /q "%APP_DIR%\\web"
  xcopy /e /i /q "%EXTRACT_DIR%\\web" "%APP_DIR%\\web" >nul
  if errorlevel 1 (
    echo Failed to update web bundle>> "%ERROR_LOG%"
    goto :fail
  )
)
if exist "%EXTRACT_DIR%\\version.txt" copy /y "%EXTRACT_DIR%\\version.txt" "%APP_DIR%\\version.txt" >nul

REM Re-provision (idempotent: trust CA, write manifest, register add-in).
"%APP_DIR%\\host.exe" --install

REM Relaunch the host. --background makes it re-spawn itself windowless and
REM drop this console, so the update does not leave a black window behind that
REM would kill the host when closed.
start "" "%APP_DIR%\\host.exe" --background

goto :success

:fail
REM Put the old binary back if the swap failed midway, then clean up.
if not exist "%APP_DIR%\\host.exe" if exist "%APP_DIR%\\host.exe.old" move /y "%APP_DIR%\\host.exe.old" "%APP_DIR%\\host.exe" >nul 2>&1
rd /s /q "%STAGING_DIR%" 2>nul
exit /b 1

:success
rd /s /q "%STAGING_DIR%" 2>nul
exit /b 0
`
}

function writeHelperScript(
  stagingDir: string,
  appDir: string,
  errorLogPath: string,
): { helperPath: string; helperArgs: string[] } {
  if (process.platform === 'win32') {
    const helperPath = path.join(stagingDir, 'apply-update.cmd')
    fs.writeFileSync(helperPath, buildWindowsHelper(appDir, errorLogPath), {
      encoding: 'utf8',
    })
    return { helperPath, helperArgs: [] }
  }
  const helperPath = path.join(stagingDir, 'apply-update.sh')
  fs.writeFileSync(helperPath, buildMacosHelper(appDir, errorLogPath), {
    encoding: 'utf8',
    mode: 0o755,
  })
  return { helperPath, helperArgs: [] }
}

export async function applyUpdate(): Promise<UpdateApplyResponse> {
  const state = readState()
  if (!state.downloadUrl) {
    return { ok: false, message: 'No update staged' }
  }

  // Refuse when running from a checkout (node + a script path). Swapping an
  // installed bundle cannot update a dev host: the running process keeps
  // executing the old sources and the helper would overwrite an unrelated
  // /Applications copy.
  const installedAppDir = resolveInstalledAppDir()
  if (!installedAppDir) {
    logger.warn({
      msg: 'refusing in-app update from a development checkout',
      execPath: process.execPath,
      argv1: process.argv[1],
    })
    return {
      ok: false,
      message:
        'This host is running from a development checkout, so it cannot install an update. ' +
        'Use scripts/install-macos.sh (macOS) or the Windows installer for a packaged app.',
    }
  }

  ensureDirs()
  const stagingDir = resolveUpdateStagingDir()
  const zipPath = path.join(stagingDir, 'update.zip')
  const errorLogPath = path.join(resolveAppDir(), 'update-error.log')

  try {
    const ctrl = new AbortController()
    const timer = setTimeout(() => ctrl.abort(), 120_000)
    let res: Response
    try {
      res = await fetch(state.downloadUrl, { signal: ctrl.signal })
    } finally {
      clearTimeout(timer)
    }
    if (!res.ok || !res.body) {
      logger.warn({ msg: 'update download failed', status: res.status })
      return { ok: false, message: 'Download failed' }
    }
    const buf = Buffer.from(await res.arrayBuffer())
    fs.writeFileSync(zipPath, buf, { mode: 0o600 })
  } catch (e) {
    logger.error({ msg: 'update download error', error: String(e) })
    return { ok: false, message: 'Download failed' }
  }

  const { helperPath, helperArgs } = writeHelperScript(stagingDir, installedAppDir, errorLogPath)

  try {
    // The helper must survive the host's imminent SIGTERM. Node's
    // `spawn(..., { detached: true, shell: true })` on Windows launches the
    // helper via `cmd.exe`, but that cmd.exe is still in the host's process
    // tree — when the host is killed, cmd.exe and its child die with it,
    // and the update never applies.
    //
    // `cmd /c start /b` creates a truly independent process: `start` opens a
    // new process group and `/b` keeps it windowless. The helper runs
    // outside the host's lifetime, which is the whole point — it waits for
    // the host to exit, then swaps the binary.
    //
    // On macOS, `nohup` + `&` in a `sh -c` achieves the same independence
    // from the parent's process group, and `detached` + `unref` ensures
    // Node won't wait for it.
    if (process.platform === 'win32') {
      const child = childProcess.spawn(
        'cmd.exe',
        ['/c', 'start', '/b', '', helperPath, ...helperArgs],
        { detached: true, stdio: 'ignore', windowsVerbatimArguments: true },
      )
      child.unref()
    } else {
      const child = childProcess.spawn(
        'nohup',
        ['sh', '-c', `"${helperPath}" ${helperArgs.join(' ')}`],
        { detached: true, stdio: 'ignore' },
      )
      child.unref()
    }
  } catch (e) {
    logger.error({ msg: 'failed to spawn update helper', error: String(e) })
    return { ok: false, message: 'Failed to start helper' }
  }

  logger.info({ msg: 'update helper spawned', stagingDir })
  return { ok: true }
}
