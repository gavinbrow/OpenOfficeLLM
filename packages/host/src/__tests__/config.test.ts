// Regression tests for config normalization.
//
// The failure these cover: zod validates the whole settings object as one
// unit, so a single out-of-range numeric field (agenticStepCap: 0, a negative
// trim threshold) made loadConfig() fall back to defaults — silently dropping
// imported providers, MCP servers and their consent, agents, and pairings.
// normalizeSettings now clamps numbers, so a bad number can never cost the
// rest of the file.

import { describe, it, expect, beforeEach, afterEach } from 'vitest'
import fs from 'node:fs'
import path from 'node:path'
import os from 'node:os'
import { CURRENT_CONFIG_VERSION, loadConfig } from '../config.js'
import { resolveConfigPath } from '../paths.js'

const TMP_DIR = path.join(os.tmpdir(), `ool-config-${process.pid}-${Date.now()}`)
let origAppData: string | undefined
let origHome: string | undefined

function writeConfig(settings: Record<string, unknown>): void {
  const p = resolveConfigPath()
  fs.mkdirSync(path.dirname(p), { recursive: true })
  fs.writeFileSync(p, JSON.stringify({ version: 3, port: 7317, settings }, null, 2), 'utf8')
}

/** Settings that are all valid except for the fields a test deliberately
 *  corrupts. Every "important" piece of live state is present so a fallback to
 *  defaults is obvious. */
function liveSettings(overrides: Record<string, unknown>): Record<string, unknown> {
  return {
    defaultMode: { word: 'direct', excel: 'propose', browser: 'propose' },
    defaultContext: { word: 'selection', excel: 'range', browser: 'page' },
    agenticStepCap: 30,
    contextTrimWarningTokens: 6000,
    showReasoning: false,
    mcpServers: [
      {
        id: 'chemistry',
        name: 'Chemistry',
        transport: 'http',
        url: 'https://mcp.example.com/mcp',
        enabled: true,
      },
    ],
    mcpToolConsent: { chemistry: { search: true } },
    mcpConfirmEveryCall: true,
    agents: [
      {
        id: 'kimi-coder',
        name: 'Kimi Coder',
        description: '',
        model: 'ollama-cloud/kimi-k2.7-code',
        source: 'opencode',
        enabled: true,
      },
    ],
    importedProviders: [
      {
        id: 'lmstudioserver',
        name: 'LM Studio',
        baseUrl: 'https://lms.example.com/v1',
        models: ['qwen'],
        enabled: true,
      },
    ],
    providerOptions: { ollamaBaseUrl: 'http://192.0.2.10:11434' },
    disabledSkills: ['outline-deck'],
    showImportedSkills: false,
    pairedExtensions: ['chrome-extension://abcdefghijklmnopabcdefghijklmnop'],
    ...overrides,
  }
}

beforeEach(() => {
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
  origAppData = process.env.APPDATA
  origHome = process.env.HOME
  const appdata = path.join(TMP_DIR, 'appdata')
  fs.mkdirSync(appdata, { recursive: true })
  process.env.APPDATA = appdata
  process.env.HOME = TMP_DIR
})

afterEach(() => {
  process.env.APPDATA = origAppData
  process.env.HOME = origHome
  fs.rmSync(TMP_DIR, { recursive: true, force: true })
})

describe('loadConfig numeric clamping', () => {
  it('keeps imported providers, MCP servers, agents and pairings when agenticStepCap is 0', () => {
    writeConfig(liveSettings({ agenticStepCap: 0 }))
    const cfg = loadConfig()

    // The bad number is clamped to the schema minimum…
    expect(cfg.settings.agenticStepCap).toBe(1)
    // …and nothing else is discarded.
    expect(cfg.settings.importedProviders).toEqual([
      {
        id: 'lmstudioserver',
        name: 'LM Studio',
        baseUrl: 'https://lms.example.com/v1',
        models: ['qwen'],
        enabled: true,
      },
    ])
    expect(cfg.settings.mcpServers).toHaveLength(1)
    expect(cfg.settings.mcpToolConsent).toEqual({ chemistry: { search: true } })
    expect(cfg.settings.agents).toHaveLength(1)
    expect(cfg.settings.pairedExtensions).toEqual([
      'chrome-extension://abcdefghijklmnopabcdefghijklmnop',
    ])
    expect(cfg.settings.providerOptions.ollamaBaseUrl).toBe('http://192.0.2.10:11434')
    expect(cfg.settings.showReasoning).toBe(false)
    expect(cfg.settings.defaultMode.word).toBe('direct')
  })

  it('clamps contextTrimWarningTokens instead of discarding the config', () => {
    writeConfig(liveSettings({ contextTrimWarningTokens: -5 }))
    const cfg = loadConfig()
    expect(cfg.settings.contextTrimWarningTokens).toBe(100)
    expect(cfg.settings.importedProviders).toHaveLength(1)
  })

  it('clamps agenticStepCap to both ends and rounds fractions', () => {
    writeConfig(liveSettings({ agenticStepCap: 1000 }))
    expect(loadConfig().settings.agenticStepCap).toBe(100)

    writeConfig(liveSettings({ agenticStepCap: 12.7 }))
    expect(loadConfig().settings.agenticStepCap).toBe(13)
  })

  it('falls back per-field for non-numeric values without wiping the config', () => {
    writeConfig(liveSettings({ agenticStepCap: '30', contextTrimWarningTokens: 'lots' }))
    const cfg = loadConfig()
    expect(cfg.settings.agenticStepCap).toBe(30)
    expect(cfg.settings.contextTrimWarningTokens).toBe(6000)
    expect(cfg.settings.mcpServers).toHaveLength(1)
  })
})

// v4 added PowerPoint as a third Office host, which means both per-host records
// gained a key. A config written before that must gain the defaults without
// losing a single value the user chose — that is the whole point of migrating
// rather than falling back to defaults.
describe('PowerPoint config migration', () => {
  it('adds the powerpoint defaults to a pre-v4 config and keeps everything else', () => {
    writeConfig(liveSettings({}))
    const cfg = loadConfig()

    expect(cfg.version).toBe(CURRENT_CONFIG_VERSION)
    expect(cfg.version).toBe(4)
    expect(cfg.settings.defaultMode.powerpoint).toBe('propose')
    expect(cfg.settings.defaultContext.powerpoint).toBe('slide')

    // The pre-existing per-host choices survive.
    expect(cfg.settings.defaultMode.word).toBe('direct')
    expect(cfg.settings.defaultMode.excel).toBe('propose')
    expect(cfg.settings.defaultContext.excel).toBe('range')
    // …and so does every non-host field.
    expect(cfg.settings.importedProviders).toHaveLength(1)
    expect(cfg.settings.mcpServers).toHaveLength(1)
    expect(cfg.settings.mcpToolConsent).toEqual({ chemistry: { search: true } })
    expect(cfg.settings.agents).toHaveLength(1)
    expect(cfg.settings.providerOptions.ollamaBaseUrl).toBe('http://192.0.2.10:11434')
    expect(cfg.settings.disabledSkills).toEqual(['outline-deck'])
    expect(cfg.settings.showImportedSkills).toBe(false)
    expect(cfg.settings.showReasoning).toBe(false)
    expect(cfg.settings.pairedExtensions).toEqual([
      'chrome-extension://abcdefghijklmnopabcdefghijklmnop',
    ])
  })

  it('leaves a powerpoint choice already present in the file alone', () => {
    writeConfig(
      liveSettings({
        defaultMode: {
          word: 'direct',
          excel: 'propose',
          powerpoint: 'agentic',
          browser: 'propose',
        },
        defaultContext: {
          word: 'selection',
          excel: 'range',
          powerpoint: 'presentation',
          browser: 'page',
        },
      }),
    )
    const cfg = loadConfig()
    expect(cfg.settings.defaultMode.powerpoint).toBe('agentic')
    expect(cfg.settings.defaultContext.powerpoint).toBe('presentation')
    expect(cfg.settings.defaultMode.word).toBe('direct')
  })
})
