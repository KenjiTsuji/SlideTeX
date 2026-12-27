import { describe, expect, it, vi } from 'vitest'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import { strFromU8, unzipSync, zipSync, strToU8 } from 'fflate'
import { createSlide, formulasFromSlides } from '../src/office/presentation'
import { typeset } from '../src/math/engine'
import { makeArtwork } from '../src/math/artwork'
import { initial } from '../src/model'

vi.stubGlobal('DOMParser', DOMParser)
vi.stubGlobal('XMLSerializer', XMLSerializer)
const formula = { ...initial, tex: '\\text{速度} > 0 \\\\ a < b' }
const artwork = makeArtwork(typeset(formula.tex), formula)
const png = Uint8Array.of(137, 80, 78, 71)
const bytes = createSlide(formula, artwork, png)

describe('portable .pptx', () => {
  it('embeds SVG and PNG, tags and valid relationships', () => {
    const parts = unzipSync(bytes)
    const text = (name: string) => strFromU8(parts[name]!)
    expect(text('ppt/presentation.xml')).toMatch(/<p:notesMasterIdLst>[\s\S]+<p:sldIdLst>/)
    expect(text('ppt/media/equation.svg')).toBe(artwork.svg)
    expect(parts['ppt/media/equation.png']).toEqual(png)
    expect(text('ppt/slides/slide1.xml')).toContain('a &lt; b')
    expect(text('ppt/slides/slide1.xml')).toContain('<p:tags r:id="rIdTex"/>')
    expect(text('[Content_Types].xml')).toContain('/ppt/tags/tag1.xml')
    for (const file in parts) {
      if (!/\.(xml|rels|svg)$/.test(file)) continue
      const doc = new DOMParser({
        onError: (_level, m) => {
          throw new Error(file + ' ' + m)
        },
      }).parseFromString(text(file), 'application/xml')
      expect(doc.documentElement).toBeDefined()
      if (file.endsWith('.rels')) {
        const base = file.replace(/_rels\/[^/]*$/, '')
        for (const rel of Array.from(doc.getElementsByTagName('Relationship'))) {
          const path = new URL(
            rel.getAttribute('Target')!,
            'https://slide.local/' + base,
          ).pathname.slice(1)
          expect(parts[path], path).toBeDefined()
        }
      }
    }
  })
  it('restores the exact equation, style, Japanese text and line breaks', () => {
    expect(formulasFromSlides(bytes)).toEqual([formula])
  })
  it('ignores unrelated and malformed tag XML', () => {
    const fake = zipSync({
      'ppt/tags/tag1.xml': strToU8('<!DOCTYPE foo><root/>'),
      'ppt/slides/slide1.xml': strToU8('hello'),
    })
    expect(() => formulasFromSlides(fake)).toThrow(/SlideTeX/)
    expect(() => formulasFromSlides(Uint8Array.of(0, 1, 2))).toThrow()
  })
})
