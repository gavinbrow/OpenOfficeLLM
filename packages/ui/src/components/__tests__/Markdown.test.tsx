import { describe, it, expect } from 'vitest'
import { render } from '@testing-library/react'
import { Markdown } from '../Markdown'

function renderMarkdown(content: string, streaming = false): HTMLElement {
  const { container } = render(<Markdown content={content} streaming={streaming} />)
  return container
}

describe('Markdown math', () => {
  it('renders $…$ as inline KaTeX', () => {
    const container = renderMarkdown('Value $x^2$ here')
    expect(container.querySelector('.katex')).toBeInTheDocument()
    expect(container.querySelector('.katex-display')).not.toBeInTheDocument()
  })

  it('renders a $$ block as display math', () => {
    const container = renderMarkdown('$$\nx^2 + y^2 = z^2\n$$')
    const display = container.querySelector('.katex-display')
    expect(display).toBeInTheDocument()
    // Display math replaces the <pre> remark-math emits; nothing is left for
    // the code-block styling to catch.
    expect(container.querySelector('pre')).not.toBeInTheDocument()
  })

  it('renders \\(…\\) and \\[…\\] as math', () => {
    const container = renderMarkdown('Speed \\(v\\), and:\n\n\\[\nE = mc^2\n\\]')
    expect(container.querySelectorAll('.katex')).toHaveLength(2)
    expect(container.querySelector('.katex-display')).toBeInTheDocument()
  })

  it('renders chemical formulas through mhchem', () => {
    const container = renderMarkdown('Water forms as $\\ce{H2 + O2 -> H2O}$.')
    // Without mhchem, KaTeX prints the unknown macro name in red and then the
    // braces as plain math, so the reaction arrow is the tell.
    expect(container.querySelector('.katex-html')).not.toHaveTextContent('\\ce')
    expect(container.querySelector('.katex-mathml')).toHaveTextContent('→')
    expect(container.querySelector('.katex-error')).not.toBeInTheDocument()
  })

  it('shows a broken formula as text instead of throwing', () => {
    const container = renderMarkdown('$\\frac{$')
    expect(container.querySelector('.katex-error')).toBeInTheDocument()
  })

  it('leaves $$ inside a code fence as code', () => {
    const container = renderMarkdown('```text\n$$x^2$$\n```')
    expect(container.querySelector('.katex')).not.toBeInTheDocument()
    expect(container.querySelector('pre code')).toHaveTextContent('$$x^2$$')
  })

  it('leaves math delimiters inside an inline code span as code', () => {
    const container = renderMarkdown('Use `$x$` for inline math.')
    expect(container.querySelector('.katex')).not.toBeInTheDocument()
    expect(container.querySelector('code')).toHaveTextContent('$x$')
  })

  it('renders an open $$ block while streaming', () => {
    const container = renderMarkdown('$$\nx^2 + 1', true)
    expect(container.querySelector('.katex-display')).toBeInTheDocument()
    expect(container.querySelector('.katex-error')).not.toBeInTheDocument()
  })

  it('strips raw HTML', () => {
    const container = renderMarkdown('<script>alert(1)</script>')
    expect(container.querySelector('script')).not.toBeInTheDocument()
  })

  it('drops a link to an unsafe protocol', () => {
    const container = renderMarkdown('[click](javascript:alert(1))')
    const link = container.querySelector('a')
    expect(link).toBeInTheDocument()
    expect(link).not.toHaveAttribute('href')
  })

  it('still highlights a ```js block', () => {
    const container = renderMarkdown('```js\nconst a = 1\n```')
    expect(container.querySelector('.hljs-keyword')).toBeInTheDocument()
  })
})
