// Empty-state suggestions are the fastest way into the product, so they have
// to fit the host. A PowerPoint pane offering "Explain the formula in the
// selected cell" is nonsense; a deck-specific prompt is the difference between
// an assistant that looks aware of what is open and one that does not.

import { describe, it, expect, beforeEach } from 'vitest'
import { render, screen } from '@testing-library/react'
import { DEFAULT_SETTINGS, type ModelInfo } from '@openofficellm/shared'
import { EmptyState } from '../EmptyState'
import { useModelsStore } from '../../store/modelsStore'
import { useSettingsStore } from '../../store/settingsStore'
import { useChatStore } from '../../store/chatStore'
import { installFakeShell } from '../../test/fakeShell'

const MODEL: ModelInfo = {
  id: 'ollama/llama3',
  name: 'llama3',
  providerId: 'ollama',
  providerName: 'Ollama',
  kind: 'local',
  capabilities: { tools: true, vision: false, streaming: true },
}

beforeEach(() => {
  useModelsStore.setState({ models: [MODEL], loading: false, error: null })
  useSettingsStore.setState({ settings: { ...DEFAULT_SETTINGS } })
  useChatStore.setState({ streaming: false })
})

describe('EmptyState suggestions', () => {
  it('offers PowerPoint-specific starting points', () => {
    installFakeShell({ host: 'powerpoint', adapter: null })
    render(<EmptyState />)

    expect(screen.getByText('Your AI assistant in PowerPoint.')).toBeInTheDocument()
    for (const prompt of screen.getAllByRole('button').map((b) => b.textContent)) {
      expect(prompt).not.toMatch(/formula|paragraph|spreadsheet|page/i)
    }
    expect(screen.getByRole('button', { name: /rewrite this slide/i })).toBeInTheDocument()
    expect(screen.getByRole('button', { name: /tighten the bullet/i })).toBeInTheDocument()
    expect(screen.getByRole('button', { name: /outline a five-slide deck/i })).toBeInTheDocument()
  })

  it('keeps Word suggestions about paragraphs and Word copy', () => {
    installFakeShell({ host: 'word', adapter: null })
    render(<EmptyState />)

    expect(screen.getByText('Your AI assistant in Word.')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: /selected paragraph/i })).toBeInTheDocument()
    expect(screen.queryByRole('button', { name: /slide/i })).not.toBeInTheDocument()
  })
})
