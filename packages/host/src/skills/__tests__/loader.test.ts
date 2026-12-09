// Skill frontmatter scope validation.
//
// `VALID_SCOPES` gates which `scope:`/`contextScope:` values survive parsing.
// A value missing from that list is dropped silently, so a browser skill asking
// for the whole page looked like a skill with no scope preference at all.

import { describe, it, expect } from 'vitest'
import { parseSkillFile } from '../loader.js'

function skillWith(scope: string) {
  return parseSkillFile(
    ['---', 'name: Page reader', `scope: ${scope}`, '---', 'Summarize the page.'].join('\n'),
    '/tmp/page-reader.md',
    'user',
  )
}

describe('parseSkillFile context scopes', () => {
  it('accepts the browser page scope', () => {
    expect(skillWith('page')?.contextScope).toBe('page')
  })

  it('accepts the document scopes', () => {
    for (const scope of ['none', 'selection', 'paragraph', 'document', 'sheet', 'range']) {
      expect(skillWith(scope)?.contextScope).toBe(scope)
    }
  })

  it('still rejects an unknown scope', () => {
    expect(skillWith('worksheet')?.contextScope).toBeUndefined()
  })
})
