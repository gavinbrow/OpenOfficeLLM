import type {
  ChatMessage,
  ChatRequest,
  ModelInfo,
  ProviderCapabilities,
  StreamEvent,
  ToolCall,
} from '@openofficellm/shared'
import {
  NetworkError,
  ProviderError,
  classifyHttpStatus,
  toStreamEvent,
  type ProviderAdapter,
} from './types.js'
import { fetchWithRetry } from './retry.js'
import { parseNdjsonStream } from './sse-parser.js'
import { logger } from '../logging.js'

const DEFAULT_BASE = 'http://127.0.0.1:11434'
const CAPS: ProviderCapabilities = { tools: true, vision: true, streaming: true }
/** How long `/api/show` may take to answer a vision lookup before the turn
 *  gives up on it. */
const SHOW_TIMEOUT_MS = 5_000

export interface OllamaConfig {
  baseUrl?: string
  id?: string
  name?: string
}

export class OllamaAdapter implements ProviderAdapter {
  readonly id: string
  readonly name: string
  readonly kind = 'local' as const
  readonly capabilities: ProviderCapabilities = CAPS
  private baseUrl: string
  /** `/api/show` answers per local model name. A model's capabilities do not
   *  change while the host is running, so each model is asked once. */
  private visionByModel = new Map<string, boolean>()

  constructor(cfg: OllamaConfig = {}) {
    this.id = cfg.id ?? 'ollama'
    this.name = cfg.name ?? 'Ollama'
    this.baseUrl = (cfg.baseUrl ?? process.env.OLLAMA_HOST ?? DEFAULT_BASE).replace(/\/+$/, '')
  }

  /** Allow the settings UI to re-point local Ollama after the adapter is created. */
  setBaseUrl(url: string): void {
    this.baseUrl = url.replace(/\/+$/, '')
  }

  isConfigured(): boolean {
    return true
  }

  async isReachable(): Promise<boolean> {
    try {
      const res = await fetchWithRetry(() => fetch(`${this.baseUrl}/api/tags`, { method: 'GET' }), {
        maxAttempts: 1,
        logTag: this.id,
      })
      return res.ok
    } catch {
      return false
    }
  }

  async listModels(): Promise<ModelInfo[]> {
    const res = await fetchWithRetry(() => fetch(`${this.baseUrl}/api/tags`), {
      logTag: this.id,
      isIdempotent: true,
    })
    if (!res.ok) {
      const body = await res.text().catch(() => '')
      throw classifyHttpStatus(res.status, body)
    }
    const json = (await res.json().catch(() => ({}))) as {
      models?: Array<{
        name?: string
        model?: string
        size?: number
        details?: {
          quantization_level?: string
          family?: string
          parameter_size?: string
          context_length?: number
        }
        capabilities?: string[]
      }>
    }
    const models = json.models ?? []
    return models.map((m) => {
      const localName = m.model ?? m.name ?? 'unknown'
      const caps: ProviderCapabilities = {
        tools: Array.isArray(m.capabilities) && m.capabilities.includes('tools'),
        // NOTE: Ollama's /api/tags response does not advertise which models
        // support vision, so this stays false here. Per-model vision is
        // resolved at chat time by supportsVision, since /api/show does
        // report it.
        vision: false,
        streaming: true,
      }
      return {
        id: `${this.id}/${localName}`,
        name: localName,
        providerId: this.id,
        providerName: this.name,
        kind: 'local',
        capabilities: caps,
        sizeBytes: m.size,
        quantization: m.details?.quantization_level || undefined,
        contextWindow: m.details?.context_length,
      } satisfies ModelInfo
    })
  }

  /** Whether one model can take images, from the `capabilities` array of its
   *  `/api/show` entry. Answers are cached; a failed lookup is not, so a model
   *  is not stuck on OCR because Ollama happened to be down the first time it
   *  was asked. The lookup gives up after a few seconds, so an Ollama that
   *  accepts the connection and never answers does not hold up the turn. */
  async supportsVision(model: string): Promise<boolean> {
    const modelLocal = stripProviderPrefix(model, this.id)
    const cached = this.visionByModel.get(modelLocal)
    if (cached !== undefined) return cached

    let vision: boolean
    try {
      const res = await fetch(`${this.baseUrl}/api/show`, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ model: modelLocal }),
        signal: AbortSignal.timeout(SHOW_TIMEOUT_MS),
      })
      if (!res.ok) throw new Error(`HTTP ${res.status}`)
      const json = (await res.json().catch(() => null)) as { capabilities?: unknown } | null
      if (!json || !Array.isArray(json.capabilities)) {
        throw new Error('malformed /api/show response')
      }
      vision = json.capabilities.includes('vision')
    } catch (e) {
      // The OCR path is the safe fallback: the model still gets the image's
      // text rather than a request it cannot accept.
      logger.warn({
        msg: 'ollama model vision support unknown, assuming none',
        model: modelLocal,
        error: String((e as Error).message ?? e),
      })
      return false
    }

    this.visionByModel.set(modelLocal, vision)
    return vision
  }

  async *stream(req: ChatRequest, signal: AbortSignal): AsyncIterable<StreamEvent> {
    const modelLocal = stripProviderPrefix(req.model, this.id)
    const body = buildOllamaChatBody(req, modelLocal)
    let res: Response
    try {
      res = await fetchWithRetry(
        () =>
          fetch(`${this.baseUrl}/api/chat`, {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify(body),
            signal,
          }),
        { signal, logTag: this.id, isIdempotent: false },
      )
    } catch (e) {
      if (signal.aborted || (e as Error).message === 'aborted') return
      throw e instanceof ProviderError ? e : new NetworkError(String((e as Error).message ?? e))
    }
    if (!res.ok) {
      const text = await res.text().catch(() => '')
      if (signal.aborted) return
      const err = classifyHttpStatus(res.status, text)
      yield { type: 'error', code: err.code, message: err.message, retryable: err.retryable }
      return
    }
    if (!res.body) {
      yield { type: 'error', code: 'upstream', message: 'no response body', retryable: true }
      return
    }
    let promptTokens = 0
    let completionTokens = 0
    try {
      for await (const ev of parseNdjsonStream(res.body)) {
        if (signal.aborted) return
        const obj = ev.obj as {
          message?: {
            role?: string
            content?: string
            thinking?: string
            tool_calls?: Array<{ function?: { name?: string; arguments?: unknown } }>
          }
          done?: boolean
          total_duration?: number
          prompt_eval_count?: number
          eval_count?: number
        }
        // `thinking` and `content` can both be present on one chunk, and
        // `thinking` is the model's scratchpad — emitting it as a delta put the
        // chain-of-thought straight into the answer.
        if (obj.message?.thinking) {
          yield { type: 'reasoning', text: obj.message.thinking }
        }
        if (obj.message?.content) {
          yield { type: 'delta', text: obj.message.content }
        }
        if (obj.message?.tool_calls && Array.isArray(obj.message.tool_calls)) {
          for (const tc of obj.message.tool_calls) {
            const toolCall: ToolCall = {
              id: `call_${Math.random().toString(36).slice(2, 10)}`,
              name: tc.function?.name ?? '',
              arguments:
                typeof tc.function?.arguments === 'string'
                  ? tc.function.arguments
                  : JSON.stringify(tc.function?.arguments ?? {}),
            }
            yield { type: 'tool_call', toolCall }
          }
        }
        if (obj.done) {
          promptTokens = obj.prompt_eval_count ?? promptTokens
          completionTokens = obj.eval_count ?? completionTokens
          if (promptTokens > 0 || completionTokens > 0) {
            yield {
              type: 'usage',
              promptTokens,
              completionTokens,
              totalTokens: promptTokens + completionTokens,
            }
          }
        }
      }
    } catch (e) {
      if (signal.aborted) return
      yield toStreamEvent(e)
    }
  }
}

function stripProviderPrefix(model: string, providerId: string): string {
  if (model.startsWith(`${providerId}/`)) return model.slice(providerId.length + 1)
  return model
}

function buildOllamaChatBody(req: ChatRequest, model: string): Record<string, unknown> {
  const messages = req.messages.map(toOllamaMessage)
  const body: Record<string, unknown> = {
    model,
    messages,
    stream: true,
  }
  if (typeof req.temperature === 'number') body.options = { temperature: req.temperature }
  if (typeof req.maxTokens === 'number') {
    body.options = { ...(body.options as Record<string, unknown>), num_predict: req.maxTokens }
  }
  if (req.tools && req.tools.length > 0) {
    // Ollama follows the OpenAI tool shape. The previous version synthesized
    // `{name, description: name, parameters: {type:'object'}}` from a bare
    // string — a schema with no properties, which tells the model every tool
    // takes no arguments.
    body.tools = req.tools.map((t) => ({
      type: 'function',
      function: { name: t.name, description: t.description, parameters: t.parameters },
    }))
  }
  return body
}

function toOllamaMessage(m: ChatMessage): Record<string, unknown> {
  const out: Record<string, unknown> = { role: m.role }
  if (typeof m.content === 'string') {
    out.content = m.content
  } else {
    // Ollama carries image bytes out-of-band in an `images` array; the text
    // blocks are concatenated into a single `content` string. If the
    // adapter is not vision-capable, the image blocks are dropped defensively
    // and a warning is logged — the host's prompt builder should have
    // OCR'd them already. Which models can see is decided per model at
    // chat time, by supportsVision.
    const textParts: string[] = []
    const imageParts: string[] = []
    for (const b of m.content) {
      if (b.type === 'text') textParts.push(b.text)
      else imageParts.push(b.data)
    }
    if (imageParts.length > 0 && !CAPS.vision) {
      logger.warn({
        msg: 'dropping image blocks for non-vision Ollama adapter',
        imageCount: imageParts.length,
      })
      imageParts.length = 0
    }
    out.content = textParts.join('')
    if (imageParts.length > 0) out.images = imageParts
  }
  if (m.toolCalls && m.toolCalls.length > 0) {
    out.tool_calls = m.toolCalls.map((tc) => ({
      type: 'function',
      function: { name: tc.name, arguments: safeParseArgs(tc.arguments) },
    }))
  }
  // Ollama identifies a tool result by the name of the tool that produced it,
  // not by a call id.
  if (m.role === 'tool' && m.toolName) out.tool_name = m.toolName
  return out
}

function safeParseArgs(args: string): unknown {
  try {
    return JSON.parse(args)
  } catch {
    return {}
  }
}
