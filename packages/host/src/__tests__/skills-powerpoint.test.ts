// PowerPoint acceptance in the skill system: the built-in deck pack exists,
// frontmatter with `powerpoint` and the new scopes parses, and host filtering
// actually selects it.

import { describe, it, expect } from 'vitest'
import { builtinSkills } from '../skills/builtin.js'
import { parseSkillFile, skillsForHost } from '../skills/loader.js'

const POWERPOINT_IDS = [
  'outline-deck',
  'rewrite-slide',
  'tighten-bullets',
  'summarize-deck',
  'proofread-deck',
]

describe('built-in PowerPoint skill pack', () => {
  it('ships every documented deck skill, hosted on powerpoint', () => {
    const all = builtinSkills()
    for (const id of POWERPOINT_IDS) {
      const s = all.find((x) => x.id === id)
      expect(s, `missing built-in skill ${id}`).toBeDefined()
      expect(s!.hosts).toEqual(['powerpoint'])
      expect(s!.builtIn).toBe(true)
      expect(s!.source).toBe('built-in')
      expect(s!.prompt!.trim().length).toBeGreaterThan(0)
    }
  })

  it('uses only scopes PowerPoint understands', () => {
    const deck = builtinSkills().filter((s) => s.hosts.includes('powerpoint'))
    for (const s of deck) {
      expect(['slide', 'presentation']).toContain(s.contextScope)
    }
  })

  it('is selected for a PowerPoint host and not for Word or Excel', () => {
    const all = builtinSkills()
    const ids = skillsForHost(all, 'powerpoint').map((s) => s.id)
    for (const id of POWERPOINT_IDS) expect(ids).toContain(id)
    expect(ids).not.toContain('rewrite-formally')
    expect(ids).not.toContain('write-formula')
  })
})

describe('parseSkillFile (powerpoint)', () => {
  it('accepts powerpoint in the hosts list', () => {
    const skill = parseSkillFile(
      ['---', 'name: Deck helper', 'hosts: [powerpoint]', '---', 'Do the deck thing.'].join('\n'),
      'deck-helper.md',
      'user',
    )
    expect(skill).not.toBeNull()
    expect(skill!.hosts).toEqual(['powerpoint'])
  })

  it('accepts the slide and presentation scopes', () => {
    for (const scope of ['slide', 'presentation']) {
      const skill = parseSkillFile(
        ['---', 'name: Scope test', `contextScope: ${scope}`, '---', 'Prompt body.'].join('\n'),
        'scope-test.md',
        'user',
      )
      expect(skill!.contextScope).toBe(scope)
    }
  })

  it('still accepts the legacy `scope` key', () => {
    const skill = parseSkillFile(
      ['---', 'name: Legacy', 'scope: presentation', '---', 'Prompt body.'].join('\n'),
      'legacy.md',
      'user',
    )
    expect(skill!.contextScope).toBe('presentation')
  })

  it('drops an unknown host rather than keeping an unusable skill', () => {
    const skill = parseSkillFile(
      ['---', 'name: Slides', 'hosts: [slides]', '---', 'Prompt body.'].join('\n'),
      'slides.md',
      'user',
    )
    expect(skill!.hosts).toEqual([])
  })
})
