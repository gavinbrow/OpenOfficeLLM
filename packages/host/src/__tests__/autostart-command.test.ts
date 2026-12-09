// The Windows logon autostart command line.
//
// Runs on any platform: autostartCommand() is pure string assembly over
// process.execPath and process.argv, both of which the tests stub.
//
// The --background flag is the load-bearing part. host.exe is a console-
// subsystem binary, so Explorer — which runs the HKCU Run entry at logon and
// has no console itself — makes Windows allocate a console window for it.
// Closing that window raises CTRL_CLOSE_EVENT, libuv delivers SIGHUP, and the
// host shuts down; autostart looks broken because the host starts and then
// quietly dies. Losing the flag from this command line reintroduces exactly
// that bug, so it is asserted in both the dev and packaged shapes.

import { describe, it, expect, afterEach, vi } from 'vitest'
import { autostartCommand } from '../register.js'

const realArgv = process.argv

function stubProcess(execPath: string, argv1: string | undefined): void {
  vi.spyOn(process, 'execPath', 'get').mockReturnValue(execPath)
  process.argv = argv1 === undefined ? [execPath] : [execPath, argv1]
}

afterEach(() => {
  vi.restoreAllMocks()
  process.argv = realArgv
})

describe('autostartCommand', () => {
  it('passes --background so the logon instance sheds its console', () => {
    stubProcess('C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM\\host.exe', undefined)
    expect(autostartCommand()).toBe(
      '"C:\\Users\\a\\AppData\\Local\\Programs\\OpenOfficeLLM\\host.exe" --background',
    )
  })

  it('includes the script path under node, still with --background', () => {
    // autostartCommand() is a Windows command builder, so it resolves the
    // script with path.win32 even when this test runs on macOS/Linux.
    stubProcess('C:\\Program Files\\nodejs\\node.exe', 'C:\\src\\dist\\index.cjs')
    expect(autostartCommand()).toBe(
      '"C:\\Program Files\\nodejs\\node.exe" "C:\\src\\dist\\index.cjs" --background',
    )
  })

  it('quotes the executable so a path with spaces survives re-parsing', () => {
    // The Run value is re-parsed as a command line, unlike the macOS plist's
    // exec-array — an unquoted "Program Files" path would split in two.
    stubProcess('C:\\Program Files\\OpenOfficeLLM\\host.exe', undefined)
    expect(autostartCommand()).toBe('"C:\\Program Files\\OpenOfficeLLM\\host.exe" --background')
  })
})
