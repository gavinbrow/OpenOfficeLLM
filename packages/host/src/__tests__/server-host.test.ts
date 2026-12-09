// Server-side host validation for PowerPoint.
//
// `?host=` filtering runs every value through isHostKind; an unknown value
// means "do not filter", so PowerPoint must be recognised explicitly or the
// pane would silently receive Word and Excel skills too. The skill-write schema
// is the other boundary: the UI can only save hosts/scopes it can name.

import { describe, it, expect } from 'vitest'
import { isHostKind, skillWriteSchema } from '../server.js'

describe('isHostKind', () => {
  it('accepts every real host, including powerpoint', () => {
    expect(isHostKind('word')).toBe(true)
    expect(isHostKind('excel')).toBe(true)
    expect(isHostKind('powerpoint')).toBe(true)
    expect(isHostKind('browser')).toBe(true)
  })

  it('rejects anything else rather than guessing', () => {
    expect(isHostKind('Presentation')).toBe(false)
    expect(isHostKind('power-point')).toBe(false)
    expect(isHostKind('none')).toBe(false)
    expect(isHostKind(undefined)).toBe(false)
    expect(isHostKind('')).toBe(false)
  })
})

describe('skillWriteSchema', () => {
  const base = { name: 'Deck helper', prompt: 'Do the thing.' }

  it('accepts powerpoint as a skill host', () => {
    const parsed = skillWriteSchema.safeParse({ ...base, hosts: ['powerpoint'] })
    expect(parsed.success).toBe(true)
    if (parsed.success) expect(parsed.data.hosts).toEqual(['powerpoint'])
  })

  it('allows all four hosts but no more', () => {
    expect(
      skillWriteSchema.safeParse({
        ...base,
        hosts: ['word', 'excel', 'powerpoint', 'browser'],
      }).success,
    ).toBe(true)
    expect(
      skillWriteSchema.safeParse({
        ...base,
        hosts: ['word', 'excel', 'powerpoint', 'browser', 'word'],
      }).success,
    ).toBe(false)
  })

  it('rejects a host it does not know', () => {
    expect(skillWriteSchema.safeParse({ ...base, hosts: ['slides'] }).success).toBe(false)
  })

  it('accepts the new deck scopes', () => {
    for (const scope of ['slide', 'presentation'] as const) {
      expect(skillWriteSchema.safeParse({ ...base, contextScope: scope }).success).toBe(true)
    }
    expect(skillWriteSchema.safeParse({ ...base, contextScope: 'deck' }).success).toBe(false)
  })

  it('defaults hosts to an empty list, meaning every host', () => {
    const parsed = skillWriteSchema.safeParse(base)
    expect(parsed.success).toBe(true)
    if (parsed.success) expect(parsed.data.hosts).toEqual([])
  })
})
