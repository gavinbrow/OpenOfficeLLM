import { describe, it, expect } from 'vitest'
import { normalizeMathDelimiters, patchUnclosedMath } from '../math'

describe('normalizeMathDelimiters', () => {
  it('rewrites inline \\(…\\) as $…$', () => {
    expect(normalizeMathDelimiters('Mass \\(m\\) and speed \\(v\\)')).toBe('Mass $m$ and speed $v$')
  })

  it('rewrites a display block \\[…\\] as a $$ block', () => {
    expect(normalizeMathDelimiters('Before\n\n\\[\nE = mc^2\n\\]\n\nAfter')).toBe(
      'Before\n\n$$\nE = mc^2\n$$\n\nAfter',
    )
  })

  it('rewrites every occurrence of both kinds', () => {
    expect(normalizeMathDelimiters('\\(a\\) then \\(b\\)')).toBe('$a$ then $b$')
    expect(normalizeMathDelimiters('\\(a\\)\n\n\\[b\\]\n\n\\(c\\)')).toBe('$a$\n\n$$\nb\n$$\n\n$c$')
  })

  it('keeps a one-line display pair that sits inside a sentence inline', () => {
    expect(normalizeMathDelimiters('Thus \\[E = mc^2\\] holds.')).toBe('Thus $$E = mc^2$$ holds.')
  })

  it('gives a display pair that stands alone on its line a block of its own', () => {
    expect(normalizeMathDelimiters('Text\n\\[E\\]\nmore')).toBe('Text\n$$\nE\n$$\nmore')
  })

  it('gives a display pair its own lines when it shares a line with prose', () => {
    // remark-math reads a line that starts with `$$` as opening a block, so an
    // opener left mid-line would be printed as text and the closing `$$` line
    // would swallow everything after it.
    expect(normalizeMathDelimiters('Thus: \\[\nE\n\\]\nmore')).toBe('Thus:\n$$\nE\n$$\nmore')
    expect(normalizeMathDelimiters('\\[\nE\n\\] where E is energy.')).toBe(
      '$$\nE\n$$\nwhere E is energy.',
    )
    expect(normalizeMathDelimiters('a \\[\nE\n\\] b')).toBe('a\n$$\nE\n$$\nb')
  })

  it('keeps the body exactly as written, indentation included', () => {
    // Un-indenting the lines of a block inside a list item ends the block
    // early, the same way it ends a code fence.
    const text = '1. Formula:\n   \\[\n   x\n   \\]\n   done.'
    expect(normalizeMathDelimiters(text)).toBe('1. Formula:\n   $$\n   x\n   $$\n   done.')
  })

  it('leaves delimiters inside a ``` fence alone', () => {
    const fenced = 'Example:\n\n```\n\\[x\\] and \\(y\\)\n```\n'
    expect(normalizeMathDelimiters(fenced)).toBe(fenced)
    expect(normalizeMathDelimiters('```\n\\[x\\]\n```\n\\(y\\)')).toBe('```\n\\[x\\]\n```\n$y$')
  })

  it('leaves delimiters inside a ~~~ fence alone', () => {
    const fenced = '~~~\n\\(x\\)\n~~~'
    expect(normalizeMathDelimiters(fenced)).toBe(fenced)
  })

  it('leaves delimiters inside an inline code span alone', () => {
    expect(normalizeMathDelimiters('Use `\\[x\\]` to quote')).toBe('Use `\\[x\\]` to quote')
    expect(normalizeMathDelimiters('`\\[x\\]` then \\(y\\)')).toBe('`\\[x\\]` then $y$')
  })

  it('leaves an escaped backslash alone', () => {
    // `\\[` is an escaped backslash followed by a literal bracket — the row
    // spacing tweak `\\[2pt]` inside an aligned block, for instance.
    expect(normalizeMathDelimiters('a \\\\[b\\\\] c')).toBe('a \\\\[b\\\\] c')
  })

  it('does not let an escaped opener pair with a real closer further down', () => {
    const text = '$$\na &= b \\\\[2pt]\nc &= d\n$$\n\nthen \\[e = f\\]'
    expect(normalizeMathDelimiters(text)).toBe('$$\na &= b \\\\[2pt]\nc &= d\n$$\n\nthen $$e = f$$')
  })

  it('still rewrites a pair that follows an escaped backslash', () => {
    expect(normalizeMathDelimiters('\\\\\\(x\\\\\\)')).toBe('\\\\$x\\\\$')
  })

  it('returns text with no LaTeX in it unchanged', () => {
    const text = 'Plain prose with `code` and\n\n```\na fence\n```'
    expect(normalizeMathDelimiters(text)).toBe(text)
  })
})

describe('patchUnclosedMath', () => {
  it('closes a $$ block that is still open', () => {
    expect(patchUnclosedMath('$$\nx = 1')).toBe('$$\nx = 1\n$$')
  })

  it('leaves a closed $$ block alone', () => {
    expect(patchUnclosedMath('$$\nx = 1\n$$')).toBe('$$\nx = 1\n$$')
  })

  it('leaves a matched inline pair alone', () => {
    expect(patchUnclosedMath('a $$x^2$$ b')).toBe('a $$x^2$$ b')
  })

  it('leaves an inline pair that is still open alone', () => {
    // A closer on a line of its own cannot reach a mid-line `$$`; it would
    // only open a second, empty block.
    expect(patchUnclosedMath('a $$x^2')).toBe('a $$x^2')
  })

  it('ignores $$ inside a code fence', () => {
    expect(patchUnclosedMath('```\n$$\n```\ntext')).toBe('```\n$$\n```\ntext')
    // An unclosed fence runs to the end of the text, exactly as parsed.
    expect(patchUnclosedMath('```\n$$\nx')).toBe('```\n$$\nx')
  })

  it('ignores $$ inside an inline code span', () => {
    expect(patchUnclosedMath('Use `$$` to open display math')).toBe('Use `$$` to open display math')
  })
})
