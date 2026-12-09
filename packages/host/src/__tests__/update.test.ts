import { describe, it, expect, vi, beforeEach, afterEach, afterAll } from 'vitest'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
// vi.mock is hoisted to the top of the file by vitest's transform. We mock
// child_process to capture the spawn arguments in the applyUpdate test.
// The mock passes through to the real implementation for all other tests
// (checkForUpdate, getCachedUpdate, skipVersion) which don't call spawn.
const __spawnCalls: { cmd: string; args: string[] }[] = []
vi.mock('node:child_process', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:child_process')>()
  return {
    ...actual,
    spawn: ((cmd: string, args: string[]) => {
      __spawnCalls.push({ cmd, args })
      // Return a fake child — never actually spawn a process.
      return {
        unref: () => {},
        on: () => {},
        kill: () => true,
        pid: 0,
        stdin: null,
        stdout: null,
        stderr: null,
        stdio: [null, null, null],
        connected: false,
        exitCode: null,
        killed: false,
      }
    }) as never,
  }
})
import {
  checkForUpdate,
  getCachedUpdate,
  skipVersion,
  applyUpdate,
  CHECK_INTERVAL_MS,
  compareVersions,
  matchAsset,
  resolveInstalledAppDir,
  buildMacosHelper,
  buildWindowsHelper,
} from '../update.js'
import { resolveUpdateStatePath, ensureDirs } from '../paths.js'
import { logger } from '../logging.js'
import { HOST_VERSION } from '../paths.js'

const TMP_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'ool-update-'))
const HOME = path.join(TMP_DIR, 'home')

// Derive version tags from HOST_VERSION so the tests don't rot on every bump.
// The "current" tag equals the running version; the "newer" tag is one minor
// release ahead; the "older" tag is one minor release behind.
const CURRENT_TAG = `v${HOST_VERSION}`
function newerTag(): string {
  const parts = HOST_VERSION.split('.').map(Number)
  parts[1] = (parts[1] ?? 0) + 1
  return 'v' + parts.join('.')
}
function olderTag(): string {
  const parts = HOST_VERSION.split('.').map(Number)
  parts[1] = Math.max(0, (parts[1] ?? 0) - 1)
  return 'v' + parts.join('.')
}
function newerVersion(): string {
  return newerTag().slice(1)
}

const ORIG_HOME = process.env.HOME
const ORIG_APPDATA = process.env.APPDATA
const ORIG_HOMEDIR = os.homedir

function fakeRelease(tagName: string): Response {
  return {
    ok: true,
    status: 200,
    json: async () => ({
      tag_name: tagName,
      published_at: '2026-01-01T00:00:00Z',
      body: 'Release notes here',
      assets: [
        {
          name: 'OpenOfficeLLM-0.2.0-macOS.zip',
          browser_download_url: 'https://example.com/mac.zip',
        },
        {
          name: 'OpenOfficeLLM-0.2.0-win.zip',
          browser_download_url: 'https://example.com/win.zip',
        },
      ],
    }),
  } as Response
}

function readStateFile(): Record<string, unknown> | null {
  try {
    return JSON.parse(fs.readFileSync(resolveUpdateStatePath(), 'utf8'))
  } catch {
    return null
  }
}

beforeEach(() => {
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
  fs.mkdirSync(HOME, { recursive: true })
  process.env.HOME = HOME
  if (process.platform === 'win32') {
    process.env.APPDATA = path.join(TMP_DIR, 'appdata')
    fs.mkdirSync(process.env.APPDATA, { recursive: true })
  }
  vi.spyOn(os, 'homedir').mockReturnValue(HOME)
  vi.spyOn(logger, 'warn').mockImplementation(() => undefined)
  vi.spyOn(logger, 'info').mockImplementation(() => undefined)
  vi.spyOn(logger, 'error').mockImplementation(() => undefined)
})

afterEach(() => {
  vi.restoreAllMocks()
  process.env.HOME = ORIG_HOME
  process.env.APPDATA = ORIG_APPDATA
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
})

afterAll(() => {
  os.homedir = ORIG_HOMEDIR
})

describe('checkForUpdate', () => {
  it('detects a newer release and writes the state file', async () => {
    const fetchSpy = vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(newerTag()))
    const res = await checkForUpdate(true)
    expect(res.updateAvailable).toBe(true)
    expect(res.latestVersion).toBe(newerVersion())
    expect(res.currentVersion).toBe(HOST_VERSION)
    expect(fetchSpy).toHaveBeenCalledTimes(1)
    const state = readStateFile()
    expect(state).not.toBeNull()
    expect(state!.latestVersion).toBe(newerVersion())
    expect(state!.downloadUrl).toBe(
      process.platform === 'win32' ? 'https://example.com/win.zip' : 'https://example.com/mac.zip',
    )
  })

  it('uses the cache when force is false and skips a second fetch', async () => {
    const fetchSpy = vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(newerTag()))
    await checkForUpdate(true)
    expect(fetchSpy).toHaveBeenCalledTimes(1)
    fetchSpy.mockClear()
    const cached = await checkForUpdate()
    expect(fetchSpy).not.toHaveBeenCalled()
    expect(cached.updateAvailable).toBe(true)
    expect(cached.latestVersion).toBe(newerVersion())
  })

  it('force=true bypasses the cache and fetches again', async () => {
    const fetchSpy = vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(newerTag()))
    await checkForUpdate(true)
    expect(fetchSpy).toHaveBeenCalledTimes(1)
    fetchSpy.mockClear()
    await checkForUpdate(true)
    expect(fetchSpy).toHaveBeenCalledTimes(1)
  })

  it('reports updateAvailable false when already up to date', async () => {
    vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(CURRENT_TAG))
    const res = await checkForUpdate(true)
    expect(res.updateAvailable).toBe(false)
    expect(res.latestVersion).toBe(HOST_VERSION)
  })

  it('returns updateAvailable false and empty latestVersion on network failure', async () => {
    vi.spyOn(globalThis, 'fetch').mockRejectedValue(new Error('boom'))
    const res = await checkForUpdate(true)
    expect(res.updateAvailable).toBe(false)
    expect(res.latestVersion).toBe('')
    expect(res.currentVersion).toBe(HOST_VERSION)
  })
})

describe('getCachedUpdate', () => {
  it('returns null when no check has run', () => {
    expect(getCachedUpdate()).toBeNull()
  })

  it('returns the cached update after a successful check', async () => {
    vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(newerTag()))
    await checkForUpdate(true)
    const cached = getCachedUpdate()
    expect(cached).not.toBeNull()
    expect(cached!.updateAvailable).toBe(true)
    expect(cached!.latestVersion).toBe(newerVersion())
  })

  it('returns null when the cached version equals the current version', async () => {
    vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(CURRENT_TAG))
    await checkForUpdate(true)
    expect(getCachedUpdate()).toBeNull()
  })

  it('returns null when the cached latest version is older than the current version', async () => {
    vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(olderTag()))
    await checkForUpdate(true)
    expect(getCachedUpdate()).toBeNull()
  })
})

describe('skipVersion', () => {
  it('marks the latest version as skipped so getCachedUpdate returns null', async () => {
    vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(newerTag()))
    await checkForUpdate(true)
    expect(getCachedUpdate()).not.toBeNull()
    skipVersion(newerVersion())
    expect(getCachedUpdate()).toBeNull()
    const state = readStateFile()
    expect(state!.skippedVersion).toBe(newerVersion())
  })
})

describe('skippedVersion on a fresh check', () => {
  it('keeps updateAvailable false after the cache is bypassed', async () => {
    const fetchSpy = vi.spyOn(globalThis, 'fetch').mockResolvedValue(fakeRelease(newerTag()))
    await checkForUpdate(true)
    skipVersion(newerVersion())
    fetchSpy.mockClear()
    const fresh = await checkForUpdate(true)
    expect(fetchSpy).toHaveBeenCalledTimes(1)
    // The version is still reported, but the skip must suppress the badge on
    // the fresh path too — the 6h cache expires and used to resurrect it.
    expect(fresh.latestVersion).toBe(newerVersion())
    expect(fresh.updateAvailable).toBe(false)
  })
})

describe('compareVersions', () => {
  it('orders a prerelease below its release', () => {
    expect(compareVersions('0.2.0-beta.2', '0.2.0')).toBe(-1)
    expect(compareVersions('0.2.0', '0.2.0-beta.2')).toBe(1)
    expect(compareVersions('0.2.0-beta.2', '0.2.0-beta.3')).toBe(-1)
    expect(compareVersions('0.2.0-rc.1', '0.2.0-beta.9')).toBe(1)
  })

  it('compares numeric prerelease identifiers numerically, not lexically', () => {
    expect(compareVersions('0.2.0-beta.9', '0.2.0-beta.10')).toBe(-1)
    expect(compareVersions('0.2.0-beta.10', '0.2.0-beta.9')).toBe(1)
  })

  it('treats numeric identifiers as lower than alphanumeric ones', () => {
    expect(compareVersions('0.2.0-1', '0.2.0-alpha')).toBe(-1)
  })

  it('ignores a leading v and build metadata', () => {
    expect(compareVersions('v0.2.0', '0.2.0')).toBe(0)
    expect(compareVersions('0.2.0+build.7', '0.2.0')).toBe(0)
  })

  it('compares plain numeric components as before', () => {
    expect(compareVersions('0.10.0', '0.9.9')).toBe(1)
    expect(compareVersions('1.0.0', '0.99.99')).toBe(1)
    expect(compareVersions('0.1.5', '0.1.5')).toBe(0)
  })
})

describe('matchAsset', () => {
  const assets = [
    { name: 'OpenOfficeLLM-0.2.0-darwin.zip', browser_download_url: 'darwin' },
    { name: 'OpenOfficeLLM-0.2.0-macOS.zip', browser_download_url: 'mac' },
    { name: 'OpenOfficeLLM-0.2.0-win.zip', browser_download_url: 'win' },
    { name: 'OpenOfficeLLM-Setup-0.2.0.exe', browser_download_url: 'setup' },
  ]

  it('picks the exact macOS artifact on darwin', () => {
    expect(matchAsset(assets, 'darwin')).toBe('mac')
  })

  it('picks the exact -win.zip on win32 and never the darwin artifact', () => {
    // Regression: /win/i also matched "darwin".
    expect(matchAsset(assets, 'win32')).toBe('win')
    expect(matchAsset([assets[0], assets[2]], 'win32')).toBe('win')
  })

  it('returns null for unsupported platforms or no matching artifact', () => {
    expect(matchAsset(assets, 'linux')).toBeNull()
    expect(matchAsset([assets[0]], 'win32')).toBeNull()
  })
})

describe('resolveInstalledAppDir', () => {
  it('derives the bundle from the running binary inside Contents/MacOS', () => {
    expect(
      resolveInstalledAppDir(
        '/Applications/OpenOfficeLLM.app/Contents/MacOS/openofficellm-host',
        'darwin',
      ),
    ).toBe('/Applications/OpenOfficeLLM.app')
  })

  it('returns null for a node process running from a checkout', () => {
    expect(resolveInstalledAppDir('/usr/local/bin/node', 'darwin')).toBeNull()
    expect(resolveInstalledAppDir('/Users/me/.nvm/node', 'darwin')).toBeNull()
  })

  it('derives the install directory from host.exe on win32', () => {
    expect(
      resolveInstalledAppDir(
        'C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM\\host.exe',
        'win32',
      ),
    ).toBe('C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM')
    expect(resolveInstalledAppDir('C:\\Program Files\\nodejs\\node.exe', 'win32')).toBeNull()
  })
})

describe('macOS update helper', () => {
  const script = buildMacosHelper('/Applications/OpenOfficeLLM.app', '/tmp/update-error.log')

  it('boots the LaunchAgent out before swapping the bundle', () => {
    const bootout = script.indexOf('launchctl bootout')
    const swap = script.indexOf('ditto -x -k')
    expect(bootout).toBeGreaterThan(-1)
    expect(swap).toBeGreaterThan(-1)
    expect(bootout).toBeLessThan(swap)
  })

  it('extracts with ditto instead of unzip', () => {
    expect(script).toContain('ditto -x -k')
    // "unzip" may be named in a comment explaining why ditto is used; the
    // forbidden thing is invoking it.
    expect(script).not.toMatch(/^unzip\s/m)
  })

  it('verifies version.txt and relaunches through launchd or open', () => {
    expect(script).toContain('version.txt mismatch after swap')
    expect(script).toContain('launchctl bootstrap')
    expect(script).toContain('open "$APP_DIR"')
    expect(script).toContain('com.openofficellm.host.plist')
  })

  it('logs failures and cleans up the staging dir on every exit path', () => {
    expect(script).toContain('update-error.log')
    // Both fail() and the success path call cleanup(), which removes the
    // whole staging dir (≈140 MB left behind before).
    expect(script).toMatch(/cleanup\(\) \{[\s\S]*rm -rf "\$STAGING_DIR"/)
    expect(script).toContain('fail()')
    expect(script).toContain('log_error "$*"')
  })

  it('uses the derived app dir rather than a hardcoded /Applications path', () => {
    expect(script).toContain("APP_DIR='/Applications/OpenOfficeLLM.app'")
  })
})

describe('Windows update helper', () => {
  const script = buildWindowsHelper(
    'C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM',
    'C:\\Users\\a\\AppData\\Roaming\\OpenOfficeLLM\\update-error.log',
  )

  it('uses a redirect-safe delay instead of timeout /t', () => {
    expect(script).toContain('ping -n 4 127.0.0.1 >nul')
    // The comment may explain why timeout is unusable; it must not be invoked.
    expect(script).not.toMatch(/^timeout\s\/t/m)
  })

  it('retries the swap until host.exe is unlockable', () => {
    expect(script).toContain(':waitunlock')
    expect(script).toContain('move /y "%APP_DIR%\\host.exe" "%APP_DIR%\\host.exe.old"')
    expect(script).toContain('WAIT_TRIES')
    expect(script).toContain('goto :fail')
  })

  it('deletes the leftover host.exe.old after success and logs failures', () => {
    expect(script).toContain('del /f /q "%APP_DIR%\\host.exe.old"')
    expect(script).toContain('update-error.log')
    expect(script).toContain('rd /s /q "%STAGING_DIR%"')
  })

  it('uses the derived install dir', () => {
    expect(script).toContain('set "APP_DIR=C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM"')
  })
})

describe('applyUpdate', () => {
  it('fails when no update has been staged', async () => {
    const res = await applyUpdate()
    expect(res.ok).toBe(false)
    expect(res.message).toBe('No update staged')
  })

  it('refuses to apply from a development checkout', async () => {
    ensureDirs()
    fs.writeFileSync(
      resolveUpdateStatePath(),
      JSON.stringify({
        lastCheckedAt: new Date().toISOString(),
        latestVersion: '99.0.0',
        downloadUrl: 'https://example.com/update.zip',
        publishedAt: null,
        releaseNotes: null,
        skippedVersion: null,
      }),
    )
    // The suite runs under node, so resolveInstalledAppDir() is null here.
    const res = await applyUpdate()
    expect(res.ok).toBe(false)
    expect(res.message).toMatch(/development checkout/)
  })
})

describe('CHECK_INTERVAL_MS', () => {
  it('is six hours — the cadence the periodic server timer relies on', () => {
    expect(CHECK_INTERVAL_MS).toBe(6 * 60 * 60 * 1000)
  })
})

describe('applyUpdate spawn', () => {
  beforeEach(() => {
    fs.rmSync(TMP_DIR, { recursive: true, force: true })
    fs.mkdirSync(HOME, { recursive: true })
    process.env.HOME = HOME
    if (process.platform === 'win32') {
      process.env.APPDATA = path.join(TMP_DIR, 'appdata')
      fs.mkdirSync(process.env.APPDATA, { recursive: true })
    }
    vi.spyOn(os, 'homedir').mockReturnValue(HOME)
    vi.spyOn(logger, 'warn').mockImplementation(() => undefined)
    vi.spyOn(logger, 'info').mockImplementation(() => undefined)
    vi.spyOn(logger, 'error').mockImplementation(() => undefined)
  })

  it('uses cmd /c start /b on Windows so the helper survives the host exit', async () => {
    // The fix changed the spawn from `spawn(helper, [], { shell: true })` to
    // `spawn('cmd.exe', ['/c', 'start', '/b', '', helperPath])` on Windows.
    // The vi.mock at the top of this file captures all spawn calls into
    // __spawnCalls; this test checks the call shape.
    __spawnCalls.length = 0

    // applyUpdate() refuses to run from a checkout, so present the packaged
    // shape for this test: a binary inside an installed bundle/dir.
    vi.spyOn(process, 'execPath', 'get').mockReturnValue(
      process.platform === 'win32'
        ? 'C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM\\host.exe'
        : '/Applications/OpenOfficeLLM.app/Contents/MacOS/openofficellm-host',
    )

    // ensureDirs creates the app data dir tree so update-state.json can be
    // written.
    ensureDirs()

    // Set up state so applyUpdate gets past the "no update staged" guard.
    const state = {
      lastCheckedAt: new Date().toISOString(),
      latestVersion: '99.0.0',
      downloadUrl: 'https://example.com/update.zip',
      publishedAt: null,
      releaseNotes: null,
      skippedVersion: null,
    }
    fs.writeFileSync(resolveUpdateStatePath(), JSON.stringify(state))

    // Mock fetch to return a tiny zip. body must be non-null or applyUpdate
    // bails before reaching spawn.
    vi.spyOn(globalThis, 'fetch').mockResolvedValue({
      ok: true,
      status: 200,
      body: new ReadableStream({
        start(ctl) {
          ctl.close()
        },
      }),
      arrayBuffer: async () => new ArrayBuffer(0),
    } as Response)

    await applyUpdate()

    expect(__spawnCalls.length).toBeGreaterThanOrEqual(1)
    const call = __spawnCalls[0]
    let helperPath: string
    if (process.platform === 'win32') {
      expect(call.cmd).toBe('cmd.exe')
      expect(call.args).toContain('/c')
      expect(call.args).toContain('start')
      expect(call.args).toContain('/b')
      helperPath = call.args.find((a) => a.endsWith('apply-update.cmd'))!
    } else {
      expect(call.cmd).toBe('nohup')
      expect(call.args).toContain('sh')
      expect(call.args).toContain('-c')
      helperPath = /^"([^"]+)"/.exec(call.args[call.args.length - 1])![1]
    }
    // The helper is written next to the staged zip, with the running bundle's
    // own path baked in.
    expect(fs.existsSync(helperPath)).toBe(true)
    const helper = fs.readFileSync(helperPath, 'utf8')
    expect(helper).toContain(
      process.platform === 'win32' ? 'Programs\\OpenOfficeLLM' : '/Applications/OpenOfficeLLM.app',
    )

    vi.restoreAllMocks()
  })
})
