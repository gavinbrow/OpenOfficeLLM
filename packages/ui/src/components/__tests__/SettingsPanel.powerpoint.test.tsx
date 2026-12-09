// The settings panel in a PowerPoint pane.
//
// PowerPoint is the third Office host, and its rows are easy to leave out by
// accident because the panel maps over hand-written lists rather than over the
// `HostKind` union. These tests pin the rows, their options, and the fact that
// changes land in PowerPoint's slot rather than Word's.

import { describe, it, expect, beforeEach, vi } from 'vitest'
import { render, screen, fireEvent } from '@testing-library/react'
import { DEFAULT_SETTINGS, type Settings } from '@openofficellm/shared'
import { SettingsPanel } from '../SettingsPanel'
import { useUiStore } from '../../store/uiStore'
import { useSettingsStore } from '../../store/settingsStore'
import { useSkillsStore } from '../../store/skillsStore'
import { installFakeShell } from '../../test/fakeShell'

installFakeShell({ host: 'powerpoint' })

/** The selects in the two-column "defaults" grids, found by their visible
 *  header. `getByLabelText` is not usable here: the wrapping label's text
 *  includes every `<option>`, so the computed name is not just "PowerPoint". */
function selectsLabelled(container: HTMLElement, label: string): HTMLSelectElement[] {
  return Array.from(container.querySelectorAll('label'))
    .filter(
      (l) => l.firstElementChild?.tagName === 'SPAN' && l.firstElementChild.textContent === label,
    )
    .map((l) => l.querySelector('select') as HTMLSelectElement)
}

beforeEach(() => {
  useUiStore.setState({ settingsOpen: true })
  useSettingsStore.setState({
    settings: { ...DEFAULT_SETTINGS },
    loading: false,
    saving: false,
    error: null,
  })
  useSkillsStore.setState({ skills: [], userDir: '/tmp/skills', loading: false, error: null })
})

describe('SettingsPanel in PowerPoint', () => {
  it('renders PowerPoint edit-mode and context rows with the shipped defaults', () => {
    const { container } = render(<SettingsPanel />)
    const [mode, context] = selectsLabelled(container, 'PowerPoint')
    expect(mode).toBeDefined()
    expect(context).toBeDefined()
    expect(mode.value).toBe('propose')
    expect(context.value).toBe('slide')
  })

  it('offers the PowerPoint scopes, not Word paragraph/document scopes', () => {
    const { container } = render(<SettingsPanel />)
    const [, context] = selectsLabelled(container, 'PowerPoint')
    expect(Array.from(context.options).map((o) => o.value)).toEqual([
      'none',
      'selection',
      'slide',
      'presentation',
    ])
    expect(Array.from(context.options).map((o) => o.textContent)).toEqual([
      'None',
      'Selection',
      'Current slide',
      'Whole deck',
    ])
  })

  it("saves PowerPoint changes into PowerPoint's slots, leaving Word alone", async () => {
    const save = vi.fn(async (next: Settings) => next)
    useSettingsStore.setState({ save })

    const { container } = render(<SettingsPanel />)
    const [mode, context] = selectsLabelled(container, 'PowerPoint')
    fireEvent.change(mode, { target: { value: 'direct' } })
    fireEvent.change(context, { target: { value: 'presentation' } })
    fireEvent.click(screen.getByRole('button', { name: 'Save' }))

    await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1))
    const saved = save.mock.calls[0][0]
    expect(saved.defaultMode.powerpoint).toBe('direct')
    expect(saved.defaultContext.powerpoint).toBe('presentation')
    expect(saved.defaultMode.word).toBe(DEFAULT_SETTINGS.defaultMode.word)
    expect(saved.defaultContext.word).toBe(DEFAULT_SETTINGS.defaultContext.word)
  })

  it('offers Follow Office as the theme that tracks PowerPoint', () => {
    render(<SettingsPanel />)
    const theme = screen.getByRole('combobox', { name: 'Theme' }) as HTMLSelectElement
    expect(Array.from(theme.options).map((o) => o.textContent)).toEqual([
      'Follow Office',
      'Light',
      'Dark',
    ])
  })

  it('includes PowerPoint in the new-skill host checkboxes', () => {
    render(<SettingsPanel />)
    fireEvent.click(screen.getByRole('button', { name: /New skill/i }))

    const powerpoint = screen.getByRole('checkbox', { name: 'PowerPoint' })
    expect(powerpoint).not.toBeChecked()
    fireEvent.click(powerpoint)
    expect(powerpoint).toBeChecked()
    // The rest of the Office hosts are still offered.
    expect(screen.getByRole('checkbox', { name: 'Word' })).toBeInTheDocument()
    expect(screen.getByRole('checkbox', { name: 'Excel' })).toBeInTheDocument()
  })
})
