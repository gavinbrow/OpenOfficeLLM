// Math delimiters for the chat markdown renderer.
//
// remark-math reads `$…$` and `$$…$$` and nothing else, but models write
// LaTeX the way LaTeX documents do: `\(…\)` inline and `\[…\]` on display.
// Those two forms used to reach the pane as literal backslashes, so they are
// rewritten to dollars before parsing — outside code only, where a `\[` is
// text the model is quoting rather than an equation it is writing.
//
// While streaming, a `$$` block whose closing delimiter has not arrived yet is
// closed provisionally, the same way Markdown.tsx closes an open ``` fence.

/** A half-open `[start, end)` range of text. */
type Range = [number, number]

interface Fence {
  char: string
  length: number
  /** True when nothing but whitespace follows the marker. */
  bare: boolean
}

/** An opening or closing fence line: at most three spaces of indent, then a
 *  run of three or more backticks or tildes. Null for any other line. */
function fenceOf(line: string): Fence | null {
  const m = /^ {0,3}(`{3,}|~{3,})(.*)$/.exec(line)
  if (!m) return null
  const marker = m[1]
  // The info string of a backtick fence may not contain a backtick: ```a`b
  // opens a code span instead of a fence.
  if (marker[0] === '`' && m[2].includes('`')) return null
  return { char: marker[0], length: marker.length, bare: m[2].trim() === '' }
}

/** Index just past the run of backticks that starts at `from`. */
function backtickRunEnd(line: string, from: number): number {
  let end = from
  while (line[end] === '`') end++
  return end
}

/** Inline code spans on one prose line, as offsets into that line. A span
 *  opens with a run of backticks and closes with the next run of the same
 *  length, so a single ` inside ``…`` is content, not a delimiter. */
function codeSpans(line: string): Range[] {
  const spans: Range[] = []
  let i = 0
  while (i < line.length) {
    if (line[i] !== '`') {
      i++
      continue
    }
    const openEnd = backtickRunEnd(line, i)
    let closeEnd = -1
    let j = openEnd
    while (j < line.length) {
      if (line[j] !== '`') {
        j++
        continue
      }
      const runEnd = backtickRunEnd(line, j)
      if (runEnd - j === openEnd - i) {
        closeEnd = runEnd
        break
      }
      j = runEnd
    }
    if (closeEnd === -1) {
      // Unmatched: a literal backtick, not the start of a code span.
      i = openEnd
    } else {
      spans.push([i, closeEnd])
      i = closeEnd
    }
  }
  return spans
}

/** Every stretch of `text` that is code — fenced blocks and inline code
 *  spans — as sorted, non-overlapping ranges. An unclosed fence runs to the
 *  end of the text, which is how the parser treats it too. */
function codeRanges(text: string): Range[] {
  const ranges: Range[] = []
  let open: Fence | null = null
  let fenceStart = 0
  let offset = 0
  for (const line of text.split('\n')) {
    const fence = fenceOf(line)
    if (open) {
      // Only a bare line of the same marker closes a fence.
      if (fence?.bare && fence.char === open.char && fence.length >= open.length) {
        ranges.push([fenceStart, offset + line.length])
        open = null
      }
    } else if (fence) {
      open = fence
      fenceStart = offset
    } else {
      for (const [from, to] of codeSpans(line)) ranges.push([offset + from, offset + to])
    }
    offset += line.length + 1
  }
  if (open) ranges.push([fenceStart, text.length])
  return ranges
}

/** The stretches of `text` that are not code: the gaps between its code
 *  ranges. */
function proseRanges(text: string): Range[] {
  const gaps: Range[] = []
  let start = 0
  for (const [from, to] of codeRanges(text)) {
    if (from > start) gaps.push([start, from])
    start = to
  }
  if (start < text.length) gaps.push([start, text.length])
  return gaps
}

function inCode(ranges: Range[], at: number): boolean {
  return ranges.some(([start, end]) => at >= start && at < end)
}

/** True when `at` is preceded by an odd number of backslashes, i.e. the
 *  backslash before it is itself escaped. `\\[` is an escaped backslash
 *  followed by a bracket; only an unescaped `\[` opens math. */
function isEscaped(text: string, at: number): boolean {
  let backslashes = 0
  for (let i = at - 1; i >= 0 && text[i] === '\\'; i--) backslashes++
  return backslashes % 2 === 1
}

/**
 * Rewrite `\(…\)` as `$…$` and `\[…\]` as `$$…$$`, leaving fenced code
 * blocks, inline code spans and backslash-escaped delimiters untouched.
 *
 * The scan is stepped by hand rather than left to `replace` so that an opener
 * which turns out to be escaped or inside code is passed over on its own. As
 * part of a larger match it would take a real pair further down with it:
 * `\\[2pt]` inside an aligned block would otherwise pair with the next `\]`.
 */
export function normalizeMathDelimiters(text: string): string {
  // An opener and the nearest closer of the same kind, which is how LaTeX
  // pairs them. Group 1 is the body of `\[…\]`, group 2 of `\(…\)`.
  const latexMath = /\\\[([\s\S]*?)\\\]|\\\(([\s\S]*?)\\\)/g
  const code = codeRanges(text)
  let out = ''
  let copied = 0
  for (let m = latexMath.exec(text); m; m = latexMath.exec(text)) {
    const openAt = m.index
    const closeAt = openAt + m[0].length - 2
    // A delimiter inside code is quoted text whichever side of the pair it is
    // on, so either one being there leaves the whole pair alone.
    if (
      isEscaped(text, openAt) ||
      isEscaped(text, closeAt) ||
      inCode(code, openAt) ||
      inCode(code, closeAt)
    ) {
      latexMath.lastIndex = openAt + 2
      continue
    }
    const replacement: [string, number, number] =
      m[1] === undefined
        ? [`$${m[2]}$`, openAt, closeAt + 2]
        : displayMath(m[1], openAt, closeAt, text)
    out += text.slice(copied, replacement[1]) + replacement[0]
    copied = replacement[2]
  }
  return copied === 0 ? text : out + text.slice(copied)
}

/**
 * Rewrite one `\[…\]` pair as `$$…$$`: the replacement, then the range of
 * `text` it stands for.
 *
 * Set on its own, the equation becomes a `$$` block, which is display math
 * only when each `$$` stands alone on its line. remark-math reads a line that
 * merely starts with `$$` as opening a block that runs to the next bare `$$`
 * line, so `Thus: \[` followed by a newline would print the opener as text and
 * then swallow everything after the closing `\]`. A line break is therefore
 * put wherever a delimiter shares its line with prose, in place of the
 * whitespace between them.
 *
 * The body is kept exactly as written, indentation included. Inside a list
 * item an un-indented line ends the block early, the same way it ends a code
 * fence, and the closing `$$` then opens a block of its own.
 */
function displayMath(
  body: string,
  openAt: number,
  closeAt: number,
  text: string,
): [string, number, number] {
  const lineStart = text.lastIndexOf('\n', openAt) + 1
  const nextLine = text.indexOf('\n', closeAt + 2)
  const lineEnd = nextLine === -1 ? text.length : nextLine
  const proseBefore = /\S/.test(text.slice(lineStart, openAt))
  const proseAfter = /\S/.test(text.slice(closeAt + 2, lineEnd))
  const lineBreak = body.indexOf('\n')

  // Sharing its line with prose and fitting on that one line, `$$…$$` is
  // inline math, which parses wherever it appears.
  if (lineBreak === -1 && (proseBefore || proseAfter)) return [`$$${body}$$`, openAt, closeAt + 2]

  let from = openAt
  let to = closeAt + 2
  if (proseBefore) {
    while (from > lineStart && /\s/.test(text[from - 1])) from--
  }
  if (proseAfter) {
    while (to < lineEnd && /\s/.test(text[to])) to++
  }

  const firstLine = body.slice(0, lineBreak === -1 ? body.length : lineBreak)
  const lastLine = body.slice(body.lastIndexOf('\n') + 1)
  return [
    (proseBefore ? '\n' : '') +
      '$$' +
      (/\S/.test(firstLine) ? '\n' : '') +
      body +
      (/\S/.test(lastLine) ? '\n' : '') +
      '$$' +
      (proseAfter ? '\n' : ''),
    from,
    to,
  ]
}

/**
 * Close a `$$` block that is still open while streaming, the math counterpart
 * of patchUnclosedFence. Does nothing once the `$$` outside code pair up.
 *
 * Only a `$$` that starts its line is closed. Mid-line, `$$` opens inline
 * math, which a closer on a line of its own cannot reach: it would be read as
 * opening a second, empty block.
 */
export function patchUnclosedMath(text: string): string {
  let count = 0
  let openAt = -1
  for (const [from, to] of proseRanges(text)) {
    const prose = text.slice(from, to)
    for (let at = prose.indexOf('$$'); at !== -1; at = prose.indexOf('$$', at + 2)) {
      count++
      openAt = from + at
    }
  }
  // An odd count leaves the last `$$` without a partner.
  if (count % 2 === 0) return text
  const lineStart = text.lastIndexOf('\n', openAt) + 1
  return /^ {0,3}$/.test(text.slice(lineStart, openAt)) ? `${text}\n$$` : text
}
