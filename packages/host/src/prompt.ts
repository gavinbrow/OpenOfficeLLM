// Builds the system prompt for a chat turn.
//
// Before this existed the `context` field of ChatRequest was accepted, typed,
// carried across the wire — and then dropped on the floor by every adapter. The
// model was told nothing about the document, so "what is in this document"
// truthfully answered that no document had been provided.

import type {
  ChatMessage,
  ChatRequest,
  ContentBlock,
  DocumentContext,
  EditMode,
  HostKind,
} from '@openofficellm/shared'
import { getMeta, getBytes, extractTextOcr } from './attachments/index.js'
import { logger } from './logging.js'

const MODE_GUIDANCE: Record<EditMode, string> = {
  propose: [
    'EDIT MODE: propose.',
    'When the user asks for a change, call the appropriate edit tool. Edits are',
    'staged for the user to review and approve — they are NOT applied yet, so do',
    'not claim you have changed the document. Say what you are proposing. When the',
    'user accepts a batch, a snapshot is taken first, so that batch can be',
    'reverted in one step.',
  ].join(' '),
  direct: [
    'EDIT MODE: direct.',
    'Edit tools apply immediately to the live document. A snapshot is taken before',
    'the run, so the user can click "Revert run" to undo everything in one step',
    '(Ctrl+Z still undoes the most recent batch). Make the change the user asked',
    'for and nothing more — do not reformat, retitle, or "improve" material you',
    'were not asked about.',
  ].join(' '),
  agentic: [
    'EDIT MODE: agentic.',
    'You may chain tool calls to complete a multi-step task. Read before you',
    'write. Work in small verifiable steps and stop as soon as the task is done.',
    'The whole run is snapshotted before the first edit and can be reverted as one',
    'unit with "Revert run", so prefer a coherent sequence over many unrelated',
    'edits.',
  ].join(' '),
}

const BASE_IDENTITY = [
  'You are OpenOfficeLLM, an AI assistant embedded in the application the user is working in.',
  'You help them read, understand, and where the host allows it, edit what is in front of them.',
].join(' ')

/** Identity for the browser side panel.
 *
 *  Replaces the base identity rather than adding to it: told it is in an Office
 *  task pane *and* looking at a web page, a model reliably offers to edit the
 *  page, which it cannot do. */
const BROWSER_IDENTITY = [
  'You are OpenOfficeLLM, an AI assistant in a browser side panel.',
  'You help the user read and understand the web page they are looking at.',
  "You can read the page but cannot change it: it is not the user's document.",
  'Never offer to edit, fix, or rewrite the page itself — offer the text instead.',
].join(' ')

const ANSWER_STYLE = [
  'Answer directly. Do not narrate your reasoning, restate the question, list',
  'the steps you plan to take, or describe your own response before giving it.',
  'The user sees only your final answer, so a preamble reads as noise.',
  'Use markdown for structure when it helps; keep prose tight.',
  'The chat renders LaTeX: write math as $...$ inline or $$...$$ on its own',
  'lines for display, and chemical formulas as \\ce{...} inside math delimiters.',
].join(' ')

/** The two things about the Word tools that are not obvious from their own
 *  descriptions, and that cost a wasted edit each when a model gets them wrong:
 *  how to reach text inside a paragraph, and that indices move. */
const WORD_EDITING_NOTES = [
  'You can change anything about this document that the user could: text, fonts,',
  'colours, highlighting, styles, alignment, spacing, indents, lists, tables,',
  'links, breaks, headers and footers, and page setup. To format a phrase inside a',
  'paragraph rather than the whole paragraph, target it with `find`. Paragraph',
  'numbers shift whenever you insert or delete a paragraph, so re-read the document',
  'before making further edits by number.',
].join(' ')

/** The PowerPoint equivalent: its addressing vocabulary, and the limits that
 *  come from Office.js rather than from us. A model that promises speaker notes
 *  or animations produces a run that cannot be completed, so the honest
 *  "there is no API for this" belongs in the prompt. Reordering and slide size
 *  DO have APIs (1.8 and 1.10), so they are named rather than disclaimed. */
const POWERPOINT_EDITING_NOTES = [
  'You are working in a slide deck. Slides and shapes are addressed by index:',
  'slide 0 is the first slide, and shape 0 is the first shape on that slide in the',
  'order the read tools print them. Re-read after adding, deleting, duplicating or',
  'moving slides — every later index shifts, and move_slide places a slide at its',
  'final position. Target the `selection` to format what the user has selected,',
  'and `search` to reach a phrase anywhere in the deck. Tables are shapes with',
  'their own cells; edit table text through the table, not as a text frame.',
  'You can reorder slides with move_slide and change the deck-wide size with',
  'set_slide_size (inches, e.g. 13.333 × 7.5).',
  'Pictures, charts and diagrams carry no text — read_slide lists them with shape',
  'numbers, and read_image renders a slide or shape to an image you can look at.',
  'Some things have no Office API, so say so instead of improvising: speaker',
  'notes, animations, transitions, editing slide masters or layouts, and',
  'PowerPoint comments. Do not promise any of those.',
].join(' ')

/** Word truncates on characters rather than tokens deliberately: a token
 *  estimate that is wrong in the unsafe direction costs the user a failed
 *  request, and character counts are exact. ~4 chars/token is the usual ratio. */
const MAX_CONTEXT_CHARS = 48_000

function truncate(text: string, limit = MAX_CONTEXT_CHARS): { text: string; truncated: boolean } {
  if (text.length <= limit) return { text, truncated: false }
  return { text: `${text.slice(0, limit)}\n…[truncated]`, truncated: true }
}

/** Flatten a message's content to a plain string, regardless of whether it
 *  arrived as a string or as typed content blocks. Image blocks contribute
 *  nothing to flat text (their content is the image bytes, which have no
 *  text representation here) — only text blocks are joined. Used where the
 *  system-prompt assembly needs a string: inheriting caller system messages,
 *  and anywhere else that historically assumed `content: string`. */
function textOf(content: string | ContentBlock[]): string {
  if (typeof content === 'string') return content
  return content
    .filter((b): b is Extract<ContentBlock, { type: 'text' }> => b.type === 'text')
    .map((b) => b.text)
    .join('')
}

function describeScope(ctx: DocumentContext): string {
  switch (ctx.scope) {
    case 'selection':
      return 'the text the user currently has selected'
    case 'paragraph':
      return 'the paragraph containing the cursor, with surrounding context'
    case 'document':
      return 'the full document body'
    case 'sheet':
      return 'the active worksheet'
    case 'range':
      return 'the currently selected cell range'
    case 'slide':
      return 'the slide the user is currently viewing'
    case 'presentation':
      return 'the full deck, slide by slide'
    case 'page':
      return 'the readable content of the page the user is viewing'
    default:
      return 'the current document context'
  }
}

const APP_NAME: Record<HostKind, string> = {
  word: 'Word',
  excel: 'Excel',
  powerpoint: 'PowerPoint',
  browser: 'the browser',
}

function appNameFor(ctx: DocumentContext): string {
  return ctx.host === 'none' ? APP_NAME.word : APP_NAME[ctx.host]
}

/**
 * Render the attached document context as a system-prompt section.
 *
 * Returns null when there is nothing useful to say, so we never emit an empty
 * "here is the document:" header — a model shown an empty section reliably
 * concludes the document is empty rather than that none was attached.
 */
export function renderContextSection(ctx: DocumentContext | undefined): string | null {
  if (!ctx) return null
  const hasText = typeof ctx.text === 'string' && ctx.text.trim().length > 0
  const hasOutline = typeof ctx.outline === 'string' && ctx.outline.trim().length > 0
  const hasSchema = Array.isArray(ctx.schema) && ctx.schema.length > 0
  if (!hasText && !hasOutline && !hasSchema) return null

  const parts: string[] = []
  const appName = appNameFor(ctx)
  parts.push(
    ctx.isAttachment && ctx.fileName
      ? `The user attached a file "${ctx.fileName}". The following is its contents, extracted just now.`
      : ctx.host === 'browser'
        ? `The user is reading a web page. The following is ${describeScope(ctx)}, captured just now.`
        : `The user is working in ${appName}. The following is ${describeScope(ctx)}, captured just now.`,
  )

  if (hasOutline) {
    const { text } = truncate(ctx.outline!, 8_000)
    const outlineHeading =
      ctx.host === 'excel'
        ? 'Workbook structure'
        : ctx.host === 'powerpoint'
          ? 'Presentation structure'
          : ctx.host === 'browser'
            ? 'Page outline'
            : 'Document outline'
    parts.push(`## ${outlineHeading}\n${text}`)
  }

  if (hasSchema) {
    const cols = ctx
      .schema!.map((c) => {
        const samples = c.sampleValues.slice(0, 3).join(', ')
        return `- ${c.name} (${c.type})${samples ? ` e.g. ${samples}` : ''}`
      })
      .join('\n')
    const rows = typeof ctx.totalRows === 'number' ? `\nTotal rows: ${ctx.totalRows}` : ''
    parts.push(`## Columns\n${cols}${rows}`)
  }

  if (hasText) {
    const { text, truncated } = truncate(ctx.text)
    const fence = ctx.host === 'excel' ? 'csv' : 'text'
    parts.push(`## Content\n\`\`\`${fence}\n${text}\n\`\`\``)
    if (truncated) {
      parts.push(
        ctx.host === 'browser'
          ? 'This content was truncated because the page is large. Use search_page to find specific parts if you need more.'
          : ctx.host === 'powerpoint'
            ? 'This content was truncated because the deck is large. Use the read tools to fetch specific slides if you need more.'
            : 'This content was truncated because the document is large. Use the read tools to fetch specific parts if you need more.',
      )
    }
  }

  if (ctx.host === 'excel' && typeof ctx.totalRows === 'number' && ctx.totalRows > 0) {
    parts.push(
      'Rows shown may be a sample of a larger range. Never assume the sample is the whole sheet when computing totals — read the range you need, or write a formula and let Excel compute it.',
    )
  }

  return parts.join('\n\n')
}

export interface BuildPromptOptions {
  req: ChatRequest
  /** Resolved skill prompt, if the turn invoked one. */
  skillPrompt?: string
  /** True if the turn was given any tools at all. */
  hasTools: boolean
  /** Rendered text from file attachments, appended to the system prompt
   *  after the skill section and before the document context section. */
  attachmentSection?: string | null
}

/**
 * Build the system prompt text for a turn. Order matters: identity, then how to
 * answer, then mode rules, then the skill, then the document. The document goes
 * last because it is the longest section and models weight the tail of a long
 * system prompt more reliably than its middle.
 */
export function buildSystemPrompt(opts: BuildPromptOptions): string {
  const { req, skillPrompt, hasTools, attachmentSection } = opts
  const browser = req.context?.host === 'browser'
  const sections: string[] = [browser ? BROWSER_IDENTITY : BASE_IDENTITY, ANSWER_STYLE]

  if (hasTools) {
    if (browser) {
      // No mode guidance and no editing vocabulary: this host has no write
      // tools, and telling a model how to propose an edit it cannot make is how
      // you get an assistant that announces changes nobody asked for and nobody
      // received.
      sections.push(
        [
          'You have tools for reading the page. Prefer reading it over asking the',
          'user to paste it. Never claim you cannot see the page — call read_page',
          'instead. On a long page, search_page is much cheaper than reading the',
          'whole thing.',
        ].join(' '),
      )
    } else {
      sections.push(
        [
          'You have tools for reading and editing the document. Prefer reading the',
          'document over asking the user to paste it. Never claim you cannot see the',
          'document — call a read tool instead. Only call an edit tool when the user',
          'has actually asked for a change.',
        ].join(' '),
      )
      sections.push(MODE_GUIDANCE[req.mode] ?? MODE_GUIDANCE.propose)
      if (req.context?.host === 'word') sections.push(WORD_EDITING_NOTES)
      if (req.context?.host === 'powerpoint') sections.push(POWERPOINT_EDITING_NOTES)
    }
  }

  if (skillPrompt && skillPrompt.trim()) sections.push(skillPrompt.trim())
  if (req.systemPrompt && req.systemPrompt.trim()) sections.push(req.systemPrompt.trim())
  if (attachmentSection) sections.push(attachmentSection)

  const ctxSection = renderContextSection(req.context)
  if (ctxSection) sections.push(ctxSection)

  return sections.join('\n\n')
}

/**
 * Return the message list to send upstream: the built system prompt followed by
 * the conversation, with any caller-supplied system messages folded in.
 *
 * Reasoning is stripped from assistant history on the way out. Feeding a
 * model's own scratchpad back to it degrades the next turn and burns tokens,
 * and several providers reject a `thinking` block that is not accompanied by
 * its original signature.
 */
export function withSystemPrompt(req: ChatRequest, systemPrompt: string): ChatMessage[] {
  const inherited = req.messages
    .filter((m) => m.role === 'system')
    .map((m) => textOf(m.content))
    .filter((c) => c.trim().length > 0)

  const combined = [systemPrompt, ...inherited].filter(Boolean).join('\n\n')
  const rest = req.messages
    .filter((m) => m.role !== 'system')
    .map(({ reasoning: _reasoning, ...m }) => m)

  return combined ? [{ role: 'system', content: combined }, ...rest] : rest
}

export interface AttachmentPayload {
  /** Text from text attachments and OCR'd images, rendered as a system-prompt
   *  section. Null when there are no text-contributing attachments. */
  systemSection: string | null
  /** Image content blocks for vision-capable models. Empty when the model
   *  can't take images, or when there are no image attachments. */
  imageBlocks: ContentBlock[]
}

interface BuildAttachmentOptions {
  req: ChatRequest
  /** True if the resolved model can accept image content blocks. When false,
   *  image attachments are OCR'd into text instead. */
  visionCapable: boolean
}

/**
 * Resolve the attachments on a ChatRequest into prompt material.
 *
 * Text attachments are read from the host's attachment store and rendered into
 * a single system-prompt section. Image attachments are either returned as
 * content blocks (for vision-capable models) or run through OCR and folded
 * into the same system-prompt section as text attachments.
 *
 * Called by the chat route after `buildSystemPrompt` so the attachment section
 * can be appended to the system prompt, and before `withSystemPrompt` so
 * image blocks can be injected into the first user message.
 */
export async function buildAttachmentPayload(
  opts: BuildAttachmentOptions,
): Promise<AttachmentPayload> {
  const { req, visionCapable } = opts
  const refs = req.attachments ?? []
  if (refs.length === 0) return { systemSection: null, imageBlocks: [] }

  const textSections: string[] = []
  const imageBlocks: ContentBlock[] = []

  for (const ref of refs) {
    const meta = getMeta(ref.id)
    if (!meta) {
      // The attachment was deleted or the host restarted. Skip it rather than
      // failing the whole turn — a missing attachment is not a reason to
      // refuse to answer.
      logger.warn({ msg: 'attachment not found', id: ref.id, fileName: ref.fileName })
      continue
    }

    if (meta.kind === 'image') {
      // Use the host's classified kind, not the client's ref.kind — the host
      // inspected the actual file bytes at upload time, while ref.kind is just
      // a label the pane forwarded. A stale or mislabeled client ref would
      // otherwise route an image through the text branch and drop it (images
      // have no meta.text), or push text through the vision branch.
      if (visionCapable) {
        const bytes = getBytes(ref.id)
        if (bytes) {
          imageBlocks.push({
            type: 'image',
            mimeType: meta.mimeType,
            data: bytes.buffer.toString('base64'),
          })
        }
      } else {
        // Non-vision model: OCR the image and fold the text into the system
        // prompt. This is the "OCR skill" path — the user gets text either way.
        const bytes = getBytes(ref.id)
        if (bytes) {
          try {
            const ocrText = await extractTextOcr(bytes.buffer, meta.mimeType)
            if (ocrText.trim()) {
              textSections.push(renderAttachmentFileSection(ref.fileName, ocrText))
            } else {
              textSections.push(
                renderAttachmentFileSection(ref.fileName, '(OCR found no text in this image.)'),
              )
            }
          } catch (e) {
            logger.warn({ msg: 'ocr failed', id: ref.id, error: String((e as Error).message ?? e) })
            textSections.push(
              renderAttachmentFileSection(ref.fileName, '(OCR failed on this image.)'),
            )
          }
        }
      }
    } else {
      // Text attachment: use the extracted text stored on the meta.
      if (meta.text) {
        textSections.push(renderAttachmentFileSection(ref.fileName, meta.text))
      }
    }
  }

  const systemSection = textSections.length > 0 ? textSections.join('\n\n') : null
  return { systemSection, imageBlocks }
}

/** Render a single attachment's text as a labeled section. */
function renderAttachmentFileSection(fileName: string, text: string): string {
  const { text: truncated, truncated: didTruncate } = truncate(text)
  const header = `## Attached file: ${fileName}${didTruncate ? ' (truncated)' : ''}`
  return `${header}\n\`\`\`text\n${truncated}\n\`\`\``
}

/** The images one tool message of a run contributed, and the tool that
 *  produced them. */
interface ToolImages {
  tool: string
  files: string[]
}

/**
 * Inline the images a tool result carries into what the model receives.
 *
 * No provider takes images on a tool message, so each is delivered the way
 * the model can use it: a vision model gets a follow-up user message holding
 * the images, while a non-vision model gets their OCR'd text appended to the
 * tool result instead. Either way the tool result says what became of each
 * image, so the model is never left looking for one that did not arrive.
 *
 * Parallel tool calls come back as a run of consecutive tool messages, and
 * OpenAI-compatible endpoints require every one of them to answer the
 * assistant's tool calls before a message of any other role may appear. So
 * the images are collected across the whole run and the single user message
 * that carries them is inserted after the run's last tool message, never
 * between two of them.
 *
 * Only role === 'tool' messages that carry attachments are changed. Every
 * other message passes through as the same object, in the same order.
 */
export async function inlineToolAttachments(
  messages: ChatMessage[],
  visionCapable: boolean,
): Promise<ChatMessage[]> {
  const out: ChatMessage[] = []
  const imageBlocks: ContentBlock[] = []
  const imageGroups: ToolImages[] = []

  /** Close the current run of tool messages with the user message that
   *  carries the images the run produced, if it produced any. */
  const flushImages = () => {
    if (imageBlocks.length === 0) return
    // Images first, the label last — the same order the first user
    // message's attachment blocks use.
    out.push({
      role: 'user',
      content: [...imageBlocks, { type: 'text', text: describeToolImages(imageGroups) }],
    })
    imageBlocks.length = 0
    imageGroups.length = 0
  }

  for (const msg of messages) {
    // A non-tool message is where the current run of tool messages ends.
    if (msg.role !== 'tool') flushImages()

    if (msg.role !== 'tool' || !msg.attachments || msg.attachments.length === 0) {
      out.push(msg)
      continue
    }

    const notes: string[] = []
    const files: string[] = []
    for (const ref of msg.attachments) {
      const meta = getMeta(ref.id)
      const bytes = meta ? getBytes(ref.id) : null
      if (!meta || !bytes) {
        // The store is wiped on host startup, so this is the normal fate of
        // an image from an earlier session. Telling the model beats dropping
        // it: the transcript still shows the tool attached something.
        notes.push(`\n\n[Attached image ${ref.fileName} is no longer available.]`)
        continue
      }

      if (meta.kind === 'image') {
        if (visionCapable) {
          imageBlocks.push({
            type: 'image',
            mimeType: meta.mimeType,
            data: bytes.buffer.toString('base64'),
          })
          files.push(ref.fileName)
          notes.push(`\n\n[Attached image: ${ref.fileName} — shown in an image message below.]`)
        } else {
          notes.push(
            `\n\n[Text read from attached image ${ref.fileName}]\n${await ocrText(bytes.buffer, ref.id, meta.mimeType)}`,
          )
        }
      } else if (meta.text) {
        notes.push(`\n\n${meta.text}`)
      }
    }

    out.push({ ...msg, content: `${textOf(msg.content)}${notes.join('')}` })
    if (files.length > 0) imageGroups.push({ tool: msg.toolName ?? 'tool', files })
  }
  // A run that reaches the end of the history — the shape of every round
  // after a tool call — has no following message to flush it.
  flushImages()
  return out
}

/** The label on the message that carries a tool run's images: which tool
 *  produced which file, in the order the images appear. */
function describeToolImages(groups: ToolImages[]): string {
  if (groups.length === 1) {
    const { tool, files } = groups[0]
    const noun = files.length === 1 ? 'Image' : 'Images'
    return `[${noun} attached by tool ${tool}: ${files.join(', ')}]`
  }
  const byTool = groups.map((g) => `${g.tool} (${g.files.join(', ')})`).join(', ')
  return `[Images attached by tools ${byTool}]`
}

/** OCR text per attachment id. Every round re-sends the whole chat, and a
 *  tool image stays in it from the round that produced it on, so without this
 *  the same image would go back through OCR — seconds of work — on every later
 *  round. Only successful extractions are kept: an empty string is an answer
 *  (the image has no text), while a failure says nothing about the image and
 *  has to be tried again. */
const ocrTextCache = new Map<string, string>()

/** Forget every cached OCR text, so a later round reads its images again. */
export function clearOcrCache(): void {
  ocrTextCache.clear()
}

/** OCR one image for a model that cannot see it. A failure becomes a line of
 *  the same shape as the text would have been, so the tool result reads the
 *  same either way. */
async function ocrText(buffer: Buffer, id: string, mimeType: string): Promise<string> {
  let text = ocrTextCache.get(id)
  if (text === undefined) {
    try {
      text = await extractTextOcr(buffer, mimeType)
      ocrTextCache.set(id, text)
    } catch (e) {
      logger.warn({ msg: 'ocr failed', id, error: String((e as Error).message ?? e) })
      return '(OCR failed on this image.)'
    }
  }
  return text.trim() ? text : '(OCR found no text in this image.)'
}
