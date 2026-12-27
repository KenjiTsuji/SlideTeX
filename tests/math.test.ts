import { describe, expect, it } from 'vitest'
import { DOMParser } from '@xmldom/xmldom'
import { typeset } from '../src/math/engine'
import { makeArtwork, rasterDimensions } from '../src/math/artwork'
import { initial, mathBody, MAX_LENGTH } from '../src/model'
import { templates } from '../src/templates'

describe('local TeX engine', () => {
  it.each(templates)('renders $title as a self-contained SVG', ({ tex }) => {
    const layout = typeset(tex)
    const { svg } = makeArtwork(layout, { ...initial, tex })
    const { documentElement } = new DOMParser().parseFromString(svg, 'image/svg+xml')
    expect(documentElement?.localName).toBe('svg')
    expect(documentElement?.getElementsByTagName('path').length).toBeGreaterThan(0)
    expect(svg).not.toMatch(/(?:currentColor|data-latex|<use |<script|href=|merror|<style|url\()/)
    expect(svg).toContain(initial.color)
    expect(layout.width).toBeGreaterThan(0)
    expect(layout.height).toBeGreaterThan(0)
  })
  it('round-trips delimiter forms', () => {
    for (const tex of ['$x$', '$$x$$', '\\(x\\)', ' \\[x\\] ']) expect(mathBody(tex)).toBe('x')
    expect(typeset('$$x$$')).toEqual(typeset('x'))
  })
  it('preserves local color and Japanese text', () => {
    const { body } = typeset(String.raw`\text{速度}=\color{red}{v}`)
    expect(body).toContain('速度')
    expect(body).toContain('fill="red"')
  })
  it('does not leak user macros between equations', () => {
    expect(typeset(String.raw`\newcommand{\mine}{42}\mine`).body).toContain('path')
    expect(() => typeset('\\mine')).toThrow(/mine/)
  })
  it('handles incomplete input and does not silently produce a red error image', () => {
    expect(() => typeset('\\frac{x}{')).toThrow()
    expect(() => typeset('\\notACommand')).toThrow(/notACommand/)
    expect(() => typeset('a'.repeat(MAX_LENGTH + 1))).toThrow()
    expect(() => typeset(String.raw`\def\x{\x}\x`)).toThrow()
  })
  it('rejects external links, scriptable content and unsafe paint servers', () => {
    for (const tex of [
      String.raw`\href{https://example.org}{x}`,
      String.raw`\require{html}`,
      String.raw`\color{url(x)}x`,
    ]) {
      expect(() => typeset(tex)).toThrow()
    }
    const image = typeset(String.raw`\text{<script>alert(1)</script>}`)
    expect(image.body).not.toContain('<script')
  })
  it('matches display style, scales proportionally and caps large canvases', () => {
    const tex = '\\frac{1}{2}'
    expect(typeset(tex, true).height).toBeGreaterThan(typeset(tex, false).height)
    const normal = makeArtwork(typeset(tex), initial)
    const large = makeArtwork(typeset(tex), { ...initial, size: initial.size * 2 })
    expect(large.width).toBeCloseTo(normal.width * 2)
    const raster = rasterDimensions({ width: 5000, height: 1000, svg: '' })
    expect(raster.width).toBe(4096)
    expect(raster.height).toBe(819)
  })
})
