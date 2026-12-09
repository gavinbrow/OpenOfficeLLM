// Manifest coverage for the PowerPoint host. The manifest is generated, so the
// only way to catch a missing <Host> block is to render it and inspect the XML.

import { describe, it, expect } from 'vitest'
import { renderManifest } from '../manifest.js'

const xml = renderManifest({ port: 7317 })

describe('manifest PowerPoint host', () => {
  it('declares Presentation among the supported Hosts', () => {
    expect(xml).toContain('<Host Name="Document"/>')
    expect(xml).toContain('<Host Name="Workbook"/>')
    expect(xml).toContain('<Host Name="Presentation"/>')
  })

  it('gives PowerPoint its own ribbon block on the Home tab', () => {
    expect(xml).toContain('<Host xsi:type="Presentation">')
    expect(xml.match(/<Host xsi:type="(Document|Workbook|Presentation)">/g)).toHaveLength(3)
    const presentation = xml.slice(xml.indexOf('<Host xsi:type="Presentation">'))
    expect(presentation).toContain('<OfficeTab id="TabHome">')
  })

  it('shares one set of ids and resources across every host', () => {
    // Three command buttons, but only one definition of each label/url resource:
    // duplicating a resource id makes the manifest invalid. `\s` matters here —
    // a bare `id="…"` also matches the tail of `resid="…"`.
    expect(xml.match(/id="OpenOfficeLLMTaskpaneButton"/g)).toHaveLength(3)
    expect(xml.match(/\sid="Group.Label"/g)).toHaveLength(1)
    expect(xml.match(/\sid="Taskpane.Url"/g)).toHaveLength(1)
    expect(xml.match(/\sid="Icon.16x16"/g)).toHaveLength(1)
  })

  it('still has no top-level Requirements that would exclude a host', () => {
    // A WordApi requirement here would stop Office loading the add-in in
    // PowerPoint. Capability checks belong to the pane at runtime.
    expect(xml).not.toMatch(/^\s*<Requirements>/m)
  })
})
