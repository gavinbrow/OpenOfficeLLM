// OpenOfficeLLM shared protocol types.
//
// Zero runtime dependencies. Consumed by `packages/host` (Node) and
// `packages/addin` (browser). Keep everything wire-format-stable: a change
// here is a change to the host service's API contract.

// ─── Chat ────────────────────────────────────────────────────────────────

export type UserRole = 'user' | 'assistant' | 'system' | 'tool'

/** A typed content block. Text messages use a plain `string`; multimodal
 *  messages (vision) use an array of these blocks. Every provider adapter
 *  translates from this shape to its native multimodal format. */
export type ContentBlock =
  { type: 'text'; text: string } | { type: 'image'; mimeType: string; data: string }

export interface ChatMessage {
  role: UserRole
  /** Message content. A plain `string` is the common case; `ContentBlock[]`
   *  is used when a turn carries image attachments (vision), and providers
   *  translate it to their native multimodal format. */
  content: string | ContentBlock[]
  /** Chain-of-thought the model emitted alongside `content`. Kept separate so
   *  it never renders as the answer, and never goes back upstream on the next
   *  turn — reasoning is a per-turn artifact, not conversation history. */
  reasoning?: string
  /** Present on assistant messages that produced a tool call, or on tool
   *  messages that carry the result. */
  toolCalls?: ToolCall[]
  /** Only on role === 'tool' messages. */
  toolCallId?: string
  /** Only on role === 'tool' messages. Ollama keys tool results by tool name
   *  rather than by call id, so both have to survive the round trip. */
  toolName?: string
  /** Images produced by a tool call, carried on role === 'tool' messages. The
   *  pane sends only the refs; the host inlines them for the model (vision)
   *  or OCRs them (non-vision). */
  attachments?: AttachmentRef[]
  /** Optional per-message id, stable across streaming so the UI can update
   *  a partial assistant message in place. */
  id?: string
  /** Model that produced this assistant message (host echoes it back). */
  model?: string
  /** Unix ms timestamp. */
  createdAt?: number
}

/** A tool the model may call, in the provider-neutral shape every adapter
 *  translates from. `parameters` is a JSON Schema object. */
export interface ToolDefinition {
  name: string
  description: string
  parameters: {
    type: 'object'
    properties: Record<string, unknown>
    required?: string[]
  }
}

export interface ToolCall {
  id: string
  /** Namespaced tool name. Document tools are bare (`replace_text`); MCP tools
   *  are namespaced `mcp__<server>__<tool>`. */
  name: string
  /** JSON-encoded arguments. */
  arguments: string
}

/** A surface the assistant can read and act on.
 *
 *  Word, Excel and PowerPoint are the Office task pane; `browser` is the Chrome
 *  extension acting on the active tab. They differ enormously in what they can
 *  write — a browser tab is somebody else's document — but they answer the same
 *  questions about scope, context and tool dispatch, which is what this union
 *  is for. */
export type HostKind = 'word' | 'excel' | 'powerpoint' | 'browser'

/** A host that may not have been detected yet, or may not exist at all — the
 *  pane opened in a plain browser during development, or an extension side
 *  panel with no eligible tab in front of it. */
export type DetectedHost = HostKind | 'none'

export type ContextScope =
  | 'none'
  | 'selection'
  | 'paragraph'
  | 'document'
  | 'sheet'
  | 'range'
  /** PowerPoint: the slide the user is on, or the whole deck. */
  | 'slide'
  | 'presentation'
  /** Browser: the readable content of the active tab. */
  | 'page'

export interface ChatRequest {
  /** Stable conversation id, scoped per document where practical. */
  conversationId?: string
  messages: ChatMessage[]
  /** `<providerId>/<modelId>` — the normalized model id from /api/models. */
  model: string
  mode: EditMode
  /** What the user has chosen to include as document context for this turn. */
  context?: DocumentContext
  /** Files the user attached for this turn. The host resolves these to
   *  extracted text (folded into the system prompt) or image content blocks
   *  (inlined into the first user message for vision-capable models). */
  attachments?: AttachmentRef[]
  /** Tools the model is allowed to call this turn. The pane sends the document
   *  tool catalog for the active host; the host service unions in the MCP tools
   *  the user has enabled. */
  tools?: ToolDefinition[]
  /** If set, invokes a skill's system-prompt template. */
  skillId?: string
  /** Optional system prompt appended after the skill template. */
  systemPrompt?: string
  /** Sampling parameters; providers map to their own shapes. */
  temperature?: number
  maxTokens?: number
  /** Host assigns and echoes back on the first event, so the pane can cancel. */
  requestId?: string
}

// ─── Streaming ───────────────────────────────────────────────────────────

export type StreamEvent =
  | { type: 'start'; requestId: string; model: string }
  | { type: 'delta'; text: string }
  /** Chain-of-thought. A separate event so the pane can render it collapsed
   *  instead of splicing it into the answer. */
  | { type: 'reasoning'; text: string }
  | { type: 'tool_call'; toolCall: ToolCall }
  | { type: 'tool_result'; toolCallId: string; result: string; isError?: boolean }
  | { type: 'usage'; promptTokens: number; completionTokens: number; totalTokens: number }
  | { type: 'cost'; estimatedCostUsd: number }
  | { type: 'done'; requestId: string; finishReason?: string }
  | { type: 'error'; code: string; message: string; retryable?: boolean }

export const isStreamError = (e: StreamEvent): e is Extract<StreamEvent, { type: 'error' }> =>
  e.type === 'error'

// ─── Models and providers ────────────────────────────────────────────────

export interface ProviderCapabilities {
  tools: boolean
  vision: boolean
  streaming: boolean
}

export interface ProviderInfo {
  id: string
  name: string
  kind: 'local' | 'cloud'
  /** True if the provider is reachable on the network right now. */
  reachable: boolean
  /** True if any secret/credential is configured for this provider. */
  configured: boolean
  capabilities: ProviderCapabilities
}

export interface ModelInfo {
  /** Fully-qualified id: `<providerId>/<modelId>`. */
  id: string
  /** Just the model part, for display. */
  name: string
  providerId: string
  /** Display label for the provider (e.g. "Ollama", "Anthropic"). */
  providerName: string
  kind: 'local' | 'cloud'
  capabilities: ProviderCapabilities
  /** Approximate context window in tokens, if known. */
  contextWindow?: number
  /** For local models, size on disk in bytes. */
  sizeBytes?: number
  /** For local models, quantization label e.g. "Q4_K_M". */
  quantization?: string
  /** Static price per 1M tokens, if known. */
  inputPricePer1k?: number
  outputPricePer1k?: number
}

// ─── Document context and edits ──────────────────────────────────────────

export interface DocumentContext {
  host: DetectedHost
  scope: ContextScope
  /** Word: selection/paragraph/body text; Excel: serialized range with
   *  sampling applied; PowerPoint: slide or deck text with shape headers. */
  text: string
  /** Word: heading outline; Excel: sheet names + used-range schema;
   *  PowerPoint: slide titles (the deck outline). */
  outline?: string
  /** Excel-only: column types inferred from sampling. */
  schema?: ColumnSchema[]
  /** Excel-only: row count of the full used range (sampling never sends all rows). */
  totalRows?: number
  /** Approximate token count the host computed for this context, for the
   *  ContextChips UI. */
  tokenEstimate?: number
  /** Original filename when this context came from a user-attached file,
   *  not the live document. The prompt builder uses this to phrase the
   *  context header as "the user attached a file" rather than "the current
   *  document context". */
  fileName?: string
  /** True when this context was built from an attachment rather than read
   *  from the live document. */
  isAttachment?: boolean
}

/** Whether an attachment contributes text or image content to the turn. */
export type AttachmentKind = 'text' | 'image'

/** Reference to a file the user attached for this turn. The pane sends only
 *  the ref; the host holds the actual bytes and extracted text, so the wire
 *  payload stays small even for large files. */
export interface AttachmentRef {
  /** Host-assigned attachment id. */
  id: string
  /** Original filename, for display in chips and the prompt. */
  fileName: string
  /** Whether this attachment contributes text or an image. */
  kind: AttachmentKind
  /** MIME type of the source file. */
  mimeType: string
  /** Approximate token count of the extracted text (text attachments) or
   *  0 for image attachments forwarded as vision blocks. */
  tokenEstimate: number
}

export interface ColumnSchema {
  name: string
  /** Inferred JS type. `null` = mixed/unknown. */
  type: 'string' | 'number' | 'boolean' | 'date' | 'null'
  sampleValues: string[]
}

export type EditMode = 'propose' | 'direct' | 'agentic'

export type Edit =
  | { kind: 'replaceSelection'; text: string }
  | { kind: 'insertAfter'; text: string }
  | { kind: 'insertBefore'; text: string }
  | { kind: 'replaceRange'; rangeId: string; text: string }
  | { kind: 'setCellValues'; sheet: string; cells: CellValue[] }
  | { kind: 'setCellFormulas'; sheet: string; cells: CellFormula[] }
  | { kind: 'applyFormatting'; rangeId: string; formatting: Record<string, unknown> }
  | { kind: 'addComment'; rangeId: string; text: string }
  // ─ Word formatting and structure ─
  | { kind: 'formatText'; target: TextTarget; formatting: TextFormatting }
  | { kind: 'insertParagraph'; at: DocumentAnchor; text: string; style?: string }
  // Paragraph lists rather than ranges: "bullet points 2 and 5" is a normal
  // request, and a from/to pair cannot express it.
  | { kind: 'deleteParagraphs'; paragraphs: number[] }
  | { kind: 'setList'; paragraphs: number[]; listType: ListType; level?: number }
  | {
      kind: 'insertTable'
      at: DocumentAnchor
      rows: string[][]
      headerRow?: boolean
      style?: string
    }
  | { kind: 'insertBreak'; at: DocumentAnchor; breakType: BreakKind }
  | { kind: 'insertHyperlink'; target: TextTarget; url: string; text?: string }
  | { kind: 'replaceAll'; find: string; replace: string; matchCase?: boolean; wholeWord?: boolean }
  | {
      kind: 'setHeaderFooter'
      part: 'header' | 'footer'
      text: string
      alignment?: TextAlignment
      pageNumber?: boolean
    }
  | { kind: 'setPageSetup'; setup: PageSetup }
  // ─ PowerPoint ─
  //
  // Addressing convention for every variant below: slide indices are
  // ZERO-BASED, exactly like Word paragraph indices — slide 0 is the first
  // slide, and the read tools print the same numbers they expect back. Shape
  // indices are zero-based positions in the slide's shape collection (Office.js
  // z-order), not shape names, which are neither stable nor guaranteed unique.
  | { kind: 'setShapeText'; slide: number; shape: number; text: string }
  /** Rewrite one cell of a table shape. `row` and `col` are ZERO-BASED cell
   *  indices. PowerPoint edits table text through the table object, never
   *  through the shape's text frame. */
  | {
      kind: 'setTableCellText'
      slide: number
      shape: number
      row: number
      col: number
      text: string
    }
  | {
      kind: 'addSlide'
      layout?: SlideLayout
      title?: string
      body?: string
    }
  | { kind: 'deleteSlides'; slides: number[] }
  | { kind: 'duplicateSlide'; slide: number }
  /** Reorder one slide. Both indices are ZERO-BASED; `to` is the FINAL position
   *  the slide should occupy, so moving slide 0 to 2 in a three-slide deck puts
   *  it last. Later slides shift to close the gap. */
  | { kind: 'moveSlide'; slide: number; to: number }
  /** Set the deck's slide size. Width and height are INCHES, consistent with
   *  `ShapeGeometry`; the adapter converts to points (PowerPoint's unit). */
  | { kind: 'setSlideSize'; width: number; height: number }
  | { kind: 'addTextBox'; slide: number; text: string; geometry?: ShapeGeometry }
  | {
      kind: 'addShape'
      slide: number
      shapeType: GeometricShape
      geometry?: ShapeGeometry
      text?: string
      fillColor?: string
      lineColor?: string
      lineWidth?: number
    }
  | {
      kind: 'addImage'
      slide: number
      /** Base64 image bytes, WITHOUT a `data:` URL prefix. */
      data: string
      /** Accepted for caller clarity; PowerPoint sniffs the image format from
       *  the bytes, so this is never sent to the API. */
      mimeType?: string
      geometry?: ShapeGeometry
      altText?: string
    }
  | {
      kind: 'addTable'
      slide: number
      rows: string[][]
      headerRow?: boolean
      geometry?: ShapeGeometry
    }
  | { kind: 'formatSlideText'; target: SlideTextTarget; formatting: SlideTextFormatting }
  | { kind: 'deleteShape'; slide: number; shape: number }
  | { kind: 'setSlideBackground'; slide: number; fill: SlideBackgroundFill }
  | { kind: 'setAltText'; slide: number; shape: number; altText: string; title?: string }
  | { kind: 'addSlideHyperlink'; target: SlideTextTarget; url: string; text?: string }

/**
 * What a Word text operation applies to.
 *
 * `selection` is the default because it matches what the user is looking at.
 * `paragraphs` carries indices the model got from read_document or
 * search_document; `search` lets it format a phrase without knowing where the
 * phrase lives, which is the only way to reach a run of text inside a paragraph.
 */
export interface TextTarget {
  kind: 'selection' | 'document' | 'paragraphs' | 'search'
  /** `paragraphs` only: zero-based indices, already expanded from any range. */
  paragraphs?: number[]
  /** `search` only: the literal text to match. */
  search?: string
  matchCase?: boolean
  wholeWord?: boolean
  /** `search` only: apply to the first hit rather than every hit. */
  firstOnly?: boolean
}

/** Where an insertion goes. A number is a zero-based paragraph index, and the
 *  new content lands after that paragraph. */
export type DocumentAnchor = number | 'start' | 'end' | 'selection'

export type TextAlignment = 'left' | 'center' | 'right' | 'justify'
export type ListType = 'bullet' | 'number' | 'none'
export type BreakKind = 'page' | 'line' | 'section' | 'sectionContinuous'

/**
 * Character- and paragraph-level formatting.
 *
 * Every field is optional and an omitted field is left alone — there is no way
 * to express "reset to default" other than naming the value you want, which is
 * deliberate: a formatter that clears unmentioned properties would wipe a
 * document's styling on the first bold request.
 */
export interface TextFormatting {
  // Character
  bold?: boolean
  italic?: boolean
  /** `true`/`false` for a single underline, or a named style such as "double". */
  underline?: boolean | string
  strikeThrough?: boolean
  doubleStrikeThrough?: boolean
  superscript?: boolean
  subscript?: boolean
  smallCaps?: boolean
  allCaps?: boolean
  /** `#RRGGBB` or a colour name. */
  color?: string
  /** `#RRGGBB`, a colour name, or `null` to clear the highlight. */
  highlightColor?: string | null
  /** Points. */
  size?: number
  /** Font family name, e.g. "Calibri". */
  font?: string

  // Paragraph
  /** Built-in or custom style name, e.g. "Heading 1". */
  style?: string
  alignment?: TextAlignment
  /** Points between lines. */
  lineSpacing?: number
  /** Points of space before/after the paragraph. */
  spaceBefore?: number
  spaceAfter?: number
  /** Points of indent. */
  leftIndent?: number
  rightIndent?: number
  firstLineIndent?: number
  /** 1–9 for outline levels, 10 for body text. */
  outlineLevel?: number
  // Pagination controls (keep-with-next, widow/orphan) are deliberately absent:
  // Office.js exposes them on styles only, never on an individual paragraph.
}

export interface PageSetup {
  orientation?: 'portrait' | 'landscape'
  /** Inches. Omitted edges keep their current margin. */
  margins?: { top?: number; bottom?: number; left?: number; right?: number }
  pageSize?: 'letter' | 'legal' | 'tabloid' | 'a3' | 'a4' | 'a5'
}

// ─── PowerPoint ──────────────────────────────────────────────────────────
//
// PowerPoint's object model is shallower than Word's: slides hold shapes,
// shapes hold text frames or tables. These types describe the subset Office.js
// actually exposes. Everything deliberately absent is listed here so the host
// prompt can be honest about it: speaker notes, animations, transitions,
// master/layout editing and comments have no API (see the plan's capability
// matrix). Slide reordering (`Slide.moveTo`, PowerPointApi 1.8) and slide size
// (`PageSetup.slideWidth/slideHeight`, 1.10) DO exist and are modelled above.
// "Not supported" is a fact to tell the model, never something to fake with a
// destructive export/delete/reinsert dance.

/** What a slide text operation applies to.
 *
 *  `selection` is the default because it matches what the user is looking at.
 *  `slide` means every text frame on that slide (tables included); `shape`
 *  narrows to one shape's text frame. `search` finds a literal phrase anywhere
 *  in the deck, which is the only way to reach a run of text inside a shape
 *  without first resolving its index.
 */
export type SlideTextTarget =
  | { kind: 'selection' }
  | { kind: 'slide'; slide: number }
  | { kind: 'shape'; slide: number; shape: number }
  | {
      kind: 'search'
      search: string
      matchCase?: boolean
      wholeWord?: boolean
      /** Apply to the first hit rather than every hit. */
      firstOnly?: boolean
    }

/**
 * Character- and paragraph-level formatting PowerPoint can actually set.
 *
 * This is deliberately NOT Word's `TextFormatting`: there are no named styles,
 * no highlight colour, no bullet-glyph setter, and no paragraph spacing or
 * indent setter (PowerPoint's `ParagraphFormat` exposes only alignment and
 * indent level). Fields the API cannot honour are not declared at all, so the
 * protocol never promises them. Every field is optional and an omitted field is
 * left alone — a formatter that cleared unmentioned properties would wipe a
 * deck's design on the first bold request.
 */
export interface SlideTextFormatting {
  // Character
  bold?: boolean
  italic?: boolean
  /** Single underline only; PowerPoint has no named underline styles. */
  underline?: boolean
  strikeThrough?: boolean
  superscript?: boolean
  subscript?: boolean
  allCaps?: boolean
  /** `#RRGGBB` or a colour name. */
  color?: string
  /** Points. */
  size?: number
  /** Font family name, e.g. "Calibri". */
  fontName?: string

  // Paragraph
  alignment?: TextAlignment
  /** `true` adds a bullet, `false` removes it. PowerPoint exposes only bullet
   *  visibility — the glyph itself has no setter. */
  bullet?: boolean
  /** Outline level within the placeholder, 0–8 (maps to `indentLevel`, 1.10). */
  level?: number
}

/** Built-in slide layout, named semantically. The adapter resolves these to the
 *  deck's own (possibly localized) layout names; they are not literal Office
 *  UI strings. */
export type SlideLayout =
  | 'titleSlide'
  | 'titleAndContent'
  | 'sectionHeader'
  | 'twoContent'
  | 'comparison'
  | 'titleOnly'
  | 'blank'
  | 'contentWithCaption'
  | 'pictureWithCaption'

/** Geometric shapes exposed by Office.js. A neutral vocabulary: the adapter
 *  maps each to the matching `PowerPoint.GeometricShapeType` member. */
export type GeometricShape =
  | 'rectangle'
  | 'roundedRectangle'
  | 'ellipse'
  | 'triangle'
  | 'rightTriangle'
  | 'diamond'
  | 'pentagon'
  | 'hexagon'
  | 'chevron'
  | 'star'
  | 'arrow'
  | 'line'
  | 'heart'
  | 'cloud'

/** Position and size on the slide. Inches, not Office.js points — slides are
 *  described in inches everywhere a human looks at them. Omitted fields keep
 *  the adapter's default placement. */
export interface ShapeGeometry {
  left?: number
  top?: number
  width?: number
  height?: number
}

/** A slide background fill. PowerPoint 1.10 exposes the background fill API;
 *  older builds refuse the edit rather than silently doing nothing.
 *
 *  `gradient` carries no stops or angle on purpose: `setGradientFill` only
 *  chooses a gradient *type*, so the adapter applies its linear gradient and
 *  the summary says the theme colours are what the deck already has. */
export type SlideBackgroundFill =
  | { type: 'solid'; color: string }
  | { type: 'gradient' }
  | {
      type: 'pattern'
      /** Pattern name as PowerPoint's pattern-fill vocabulary, e.g. "percent50". */
      pattern: string
      foregroundColor: string
      backgroundColor: string
    }
  | {
      type: 'picture'
      /** Base64 image bytes, WITHOUT a `data:` URL prefix. */
      data: string
      /** Accepted for caller clarity; PowerPoint sniffs the image format from
       *  the bytes, so this is never sent to the API. */
      mimeType?: string
    }

export interface CellValue {
  /** e.g. "A1" or "B12". */
  cell: string
  value: string | number | boolean | null
}

export interface CellFormula {
  cell: string
  formula: string
}

/** Opaque snapshot the host/pane can pass around for revert. The actual
 *  payload is host-specific (OOXML for Word, values+formulas for Excel) and
 *  lives in the pane; the host only sees an id + size. */
export interface Snapshot {
  id: string
  host: HostKind
  /** ISO timestamp. */
  createdAt: string
  /** Approximate byte size, for warnings on large documents. */
  sizeBytes: number
}

// ─── Skills, MCP ─────────────────────────────────────────────────────────

export interface Skill {
  id: string
  name: string
  description: string
  /** Which hosts this skill applies to. Empty = every host. */
  hosts: HostKind[]
  mode?: EditMode
  /** Override the selected model when the skill is invoked. */
  model?: string
  icon?: string
  /** Optional context scope the skill implies. */
  contextScope?: ContextScope
  /** The system-prompt template, with `{{selection}}`, `{{document}}`, etc. */
  prompt?: string
  /** True if the skill ships with the app, false if user-authored. */
  builtIn: boolean
  /** Where the skill came from, for the settings list. */
  source: 'built-in' | 'user' | 'opencode'
  /** Absolute path for user skills, so the editor can write back. Never set
   *  for built-ins or opencode imports (which are read-only). */
  path?: string
}

/** Persisted MCP server definition. Lives in config.json, not in the pane. */
export interface McpServerConfig {
  id: string
  name: string
  transport: 'stdio' | 'http'
  /** stdio only. */
  command?: string
  args?: string[]
  /** stdio only. Merged over the host's own environment. */
  env?: Record<string, string>
  /** http only. */
  url?: string
  /** http only. Sent on every request; values may name a secret to resolve
   *  rather than carrying it inline — see `McpHeaderRef`. */
  headers?: Record<string, string>
  /** False keeps the server defined but never started. */
  enabled: boolean
  /** Whether this server came from an opencode import. */
  imported?: boolean
}

/** Agent/subagent definition imported from opencode or created by the user. */
export interface AgentConfig {
  id: string
  name: string
  description: string
  model: string
  /** Default mode for this agent's runs. */
  mode?: EditMode
  /** Allow the agent to use tools. */
  tools?: boolean
  /** Permission profile, copied from opencode. */
  permissions?: Record<string, string>
  /** Where this agent came from. */
  source: 'opencode' | 'user'
  /** Whether the user has enabled this agent. */
  enabled: boolean
}

/** Provider definition imported from opencode. We keep a lightweight record
 *  so the settings UI can show imported providers and the host can recreate
 *  them on startup. */
export interface ImportedProviderConfig {
  id: string
  name: string
  /** OpenAI-compatible base URL. */
  baseUrl: string
  /** Model aliases / hints. */
  models?: string[]
  /** Whether the user has enabled this provider. */
  enabled: boolean
}

/** Provider-specific runtime options persisted in settings. */
export interface ProviderOptions {
  /** Custom base URL for the local Ollama adapter. */
  ollamaBaseUrl?: string
}

export type McpServerStatus = 'stopped' | 'starting' | 'ready' | 'error'

export interface McpServerInfo extends McpServerConfig {
  status: McpServerStatus
  /** Populated when status === 'error'. Already redacted. */
  error?: string
  tools: McpTool[]
}

export interface McpTool {
  serverId: string
  name: string
  description?: string
  /** JSON-schema of the tool's input. */
  inputSchema?: Record<string, unknown>
  /** Whether the user has opted this specific tool in. */
  enabled: boolean
}

export interface McpCallRequest {
  serverId: string
  tool: string
  arguments: Record<string, unknown>
}

export interface McpCallResponse {
  /** Text rendering of the tool result, ready to hand back to the model. */
  content: string
  isError: boolean
  /** Image content returned by an MCP tool, stored host-side. */
  attachments?: AttachmentRef[]
}

// ─── Settings ────────────────────────────────────────────────────────────

export interface Settings {
  /** Default `<providerId>/<modelId>`. */
  defaultModel?: string
  /** Default edit mode, per host. */
  defaultMode: Record<HostKind, EditMode>
  /** Context defaults per host. */
  defaultContext: Record<HostKind, ContextScope>
  /** Theme override; undefined = follow Office. */
  theme?: 'light' | 'dark'
  /** Token threshold for trimming warnings. */
  contextTrimWarningTokens: number
  /** Tool-calling rounds allowed in one turn. Applies to both modes: a
   *  formatting request routinely needs a read, several edits and a re-read,
   *  and a cap that stops short of that just abandons the task half-done. */
  agenticStepCap: number
  /** Show the model's chain-of-thought in a collapsed block. Off means it is
   *  discarded entirely. Either way it never renders as the answer. */
  showReasoning: boolean
  /** Defined MCP servers. */
  mcpServers: McpServerConfig[]
  /** Per-server, per-tool opt-in. A tool absent from this map is DISABLED —
   *  the default for every newly discovered tool is off, so a server that
   *  gains tools on upgrade cannot silently gain reach. */
  mcpToolConsent: Record<string, Record<string, boolean>>
  /** Prompt before every MCP tool call, even for tools already enabled. */
  mcpConfirmEveryCall: boolean
  /** Agents/subagents the user has imported or created. */
  agents: AgentConfig[]
  /** Providers imported from opencode (e.g. LM-Studio, Ollama Cloud). */
  importedProviders: ImportedProviderConfig[]
  /** Global per-provider runtime options. */
  providerOptions: ProviderOptions
  /** Skill ids the user has explicitly disabled. */
  disabledSkills: string[]
  /** Whether to show imported opencode skills alongside built-ins. */
  showImportedSkills: boolean
  /** Origins of browser extensions the user has paired with this host, as
   *  exact `chrome-extension://<id>` strings.
   *
   *  An origin listed here may read the auth token from `/pair` and call the
   *  API cross-origin. That is the entire trust decision, which is why it is a
   *  deliberate list the user adds to rather than anything inferred. */
  pairedExtensions: string[]
}

export const DEFAULT_SETTINGS: Settings = {
  defaultModel: undefined,
  // The browser cannot be edited the way a document can, so its mode is fixed
  // at 'propose' in the UI; the entry exists so the record is total.
  defaultMode: { word: 'propose', excel: 'propose', powerpoint: 'propose', browser: 'propose' },
  defaultContext: {
    word: 'selection',
    excel: 'range',
    powerpoint: 'slide',
    browser: 'page',
  },
  theme: undefined,
  contextTrimWarningTokens: 6000,
  agenticStepCap: 30,
  showReasoning: true,
  mcpServers: [],
  mcpToolConsent: {},
  mcpConfirmEveryCall: false,
  agents: [],
  importedProviders: [],
  providerOptions: {},
  disabledSkills: [],
  showImportedSkills: true,
  pairedExtensions: [],
}

/** The step cap shipped as 10, which cut agentic Word work off partway through
 *  routine multi-edit tasks. A config written before the raise still holds that
 *  exact value, so treat it as "never chosen" and adopt the new default. Any
 *  other number is a cap the user actually picked, and is left alone. */
const SUPERSEDED_STEP_CAP = 10

export function migrateStepCap(stored: unknown): number {
  if (typeof stored !== 'number' || !Number.isFinite(stored)) {
    return DEFAULT_SETTINGS.agenticStepCap
  }
  return stored === SUPERSEDED_STEP_CAP ? DEFAULT_SETTINGS.agenticStepCap : stored
}

// ─── Health / API envelope ───────────────────────────────────────────────

export interface HealthResponse {
  status: 'ok' | 'degraded' | 'down'
  version: string
  port: number
  uptimeSeconds: number
  /** True when the host has seen a newer version on the update feed. */
  updateAvailable?: boolean
  /** Latest version available on the update feed, if a check has run. */
  latestVersion?: string
}

/** Server echoes the request id it assigned for a chat, so the pane can
 *  cancel. */
export interface ChatAcceptedResponse {
  requestId: string
}

export interface ApiError {
  code: string
  message: string
  retryable?: boolean
}

// ─── Update check / apply ─────────────────────────────────────────────────

export interface UpdateCheckResponse {
  updateAvailable: boolean
  currentVersion: string
  latestVersion: string
  /** ISO timestamp of the release, for the "released" line in the UI. */
  publishedAt?: string
  /** Short release notes body (already markdown-trimmed by the host). */
  releaseNotes?: string
}

export interface UpdateApplyResponse {
  ok: boolean
  message?: string
}
