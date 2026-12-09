// Totality of the per-host settings records that the UI renders from.
//
// `Settings.defaultMode` and `defaultContext` are `Record<HostKind, …>`, so the
// compiler keeps the *shipped* defaults honest. What the compiler cannot see is
// a panel that only maps over a hand-written subset of hosts, or a default
// scope that the host's picker will not offer. These checks pin both, and they
// will fail the moment a fourth Office host joins the union.

import { describe, it, expect } from 'vitest'
import { DEFAULT_SETTINGS, type HostKind } from '@openofficellm/shared'
import { SCOPES_FOR_HOST } from '../adapter'

const HOSTS: HostKind[] = ['word', 'excel', 'powerpoint', 'browser']

describe('per-host settings records', () => {
  it('cover every host kind, PowerPoint included', () => {
    expect(Object.keys(DEFAULT_SETTINGS.defaultMode).sort()).toEqual([...HOSTS].sort())
    expect(Object.keys(DEFAULT_SETTINGS.defaultContext).sort()).toEqual([...HOSTS].sort())
    expect(Object.keys(SCOPES_FOR_HOST).sort()).toEqual([...HOSTS].sort())
  })

  it.each(HOSTS)('give %s a default context its own scope picker offers', (host) => {
    expect(SCOPES_FOR_HOST[host]).toContain(DEFAULT_SETTINGS.defaultContext[host])
  })

  it('ship PowerPoint defaults: propose mode, current slide', () => {
    expect(DEFAULT_SETTINGS.defaultMode.powerpoint).toBe('propose')
    expect(DEFAULT_SETTINGS.defaultContext.powerpoint).toBe('slide')
  })

  it('offer the PowerPoint scopes in the documented order', () => {
    expect(SCOPES_FOR_HOST.powerpoint).toEqual(['none', 'selection', 'slide', 'presentation'])
  })
})
