import { beforeAll, describe, expect, it, vi } from 'vitest'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import { strFromU8, strToU8, unzipSync, zipSync, type Unzipped } from 'fflate'
import pptxgen from 'pptxgenjs'
import { openDeck, saveCopy, type Deck } from '../src/office/deck'
import { createSlide } from '../src/office/presentation'
import { child, nodes, ns, readXml, writeXml } from '../src/office/parts'
import { initial } from '../src/model'

vi.stubGlobal('DOMParser', DOMParser)
vi.stubGlobal('XMLSerializer', XMLSerializer)
const formula = { ...initial, tex: 'x^2+y^2=z^2' }
const change = { ...initial, tex: 'a < b', size: 42 }
const art = { width: 240, height: 40, svg: '<svg/>' }
const other = { width: 300, height: 80, svg: '<svg id="new"/>' }
const png = Uint8Array.of(1, 2, 3)
const png2 = Uint8Array.of(2, 4, 6)
const original = createSlide(formula, art, png)
const path = 'ppt/slides/slide1.xml'
const tag = 'ppt/tags/tag1.xml'
const rel = 'ppt/slides/_rels/slide1.xml.rels'
const contentTypes = '[Content_Types].xml'
const text = (parts: Unzipped, key: string) => strFromU8(parts[key]!)
const apply = (parts: Unzipped, key: string, callback: (v: string) => string) => {
  parts[key] = strToU8(callback(text(parts, key)))
}
const reopen = (parts: Unzipped) => openDeck(zipSync(parts), 'Slides.pptx')
const edit = (deck: Deck, id = '2') =>
  saveCopy(deck, { slide: 1, shapeId: id }, change, other, png2)
const sources = (deck: Deck) =>
  deck.slides.map((slide) => slide.equations.map((eq) => eq.data.formula.tex))

describe('editing a copy of an existing deck', () => {
  let two: Uint8Array
  beforeAll(async () => {
    const pptx = new pptxgen()
    pptx.layout = 'LAYOUT_4x3'
    pptx.addSlide().addText('First slide', { x: 2, y: 1 }).addNotes('Preserve my notes.')
    pptx.addSlide().addText('Second slide', { x: 1, y: 1 })
    two = (await pptx.write({ outputType: 'uint8array' })) as Uint8Array
  })
  it('reads actual slide order and adds multiple independent equations to a chosen slide', () => {
    const parts = unzipSync(two)
    apply(parts, 'ppt/presentation.xml', (xml) =>
      xml.replace(/(<p:sldId [^>]+\/>)(<p:sldId [^>]+\/>)/, '$2$1'),
    )
    const deck = reopen(parts)
    expect(deck.size).toEqual({ width: 720, height: 540 })
    expect(deck.slides.map((s) => s.title)).toEqual(['Second slide', 'First slide'])
    const one = saveCopy(deck, { slide: 1 }, formula, art, png)
    const both = saveCopy(one.deck, { slide: 1 }, change, other, png2)
    const result = openDeck(both.bytes, 'After.pptx')
    expect(sources(result)).toEqual([[formula.tex, change.tex], []])
    expect(sources(deck)).toEqual([[], []])
    expect(one.target.shapeId).not.toEqual(both.target.shapeId)
    for (const file of Object.keys(deck.files)) {
      if (
        ['ppt/slides/slide2.xml', 'ppt/slides/_rels/slide2.xml.rels', contentTypes].includes(file)
      )
        continue
      expect(result.files[file], file).toEqual(deck.files[file])
    }
    expect(text(result.files, 'ppt/slides/slide2.xml')).toContain('Second slide')
    expect(text(result.files, 'ppt/slides/slide2.xml')).toContain('x="3048000"')
  })
  it('keeps center, manual scale, rotation, custom tags, other content and original media on disk', () => {
    const files = unzipSync(original)
    apply(files, path, (xml) =>
      xml.replace(
        /<a:xfrm><a:off [^>]+\/><a:ext [^>]+\/><\/a:xfrm>/,
        '<a:xfrm rot="600000"><a:off x="1270000" y="508000"/><a:ext cx="6096000" cy="1016000"/></a:xfrm>',
      ),
    )
    apply(files, tag, (xml) =>
      xml.replace('</p:tagLst>', '<p:tag name="CUSTOM" val="kept"/></p:tagLst>'),
    )
    const input = reopen(files)
    const { bytes } = edit(input)
    expect(input.files['ppt/media/equation.png']).toEqual(png)
    const after = openDeck(bytes, 'After.pptx')
    expect(sources(after)).toEqual([[change.tex]])
    expect(Object.keys(after.files).sort()).toEqual(Object.keys(input.files).sort())
    expect(after.files['ppt/media/equation.png']).toEqual(png2)
    expect(text(after.files, 'ppt/media/equation.svg')).toBe(other.svg)
    expect(text(after.files, tag)).toContain('val="kept"')
    const output = text(after.files, path)
    expect(output).toContain(
      '<a:xfrm rot="600000"><a:off x="508000" y="0"/><a:ext cx="7620000" cy="2032000"/>',
    )
    expect(output).toContain('a &lt; b')
    expect(output).not.toContain(formula.tex)
    expect(() => edit(input, '80')).toThrow(/safely/)
  })
  it('separates a copied picture and tags sharing the same slide relationships', () => {
    const files = unzipSync(original)
    const doc = readXml(files, path)
    const a = nodes(doc, ns.p, 'pic')[0]!
    const b = a.cloneNode(true) as Element
    nodes(b, ns.p, 'cNvPr')[0]!.setAttribute('id', '3')
    a.parentNode!.appendChild(b)
    writeXml(files, path, doc)
    const result = edit(reopen(files), '3')
    const after = openDeck(result.bytes, 'After.pptx')
    expect(sources(after)).toEqual([[formula.tex, change.tex]])
    expect(after.files['ppt/media/equation.png']).toEqual(png)
    expect(after.files['ppt/media/equation2.png']).toEqual(png2)
    expect(text(after.files, rel)).toContain('rIdTex2')
    expect(text(after.files, contentTypes)).toContain('tag2.xml')
    const again = edit(after, '3')
    expect(Object.keys(again.deck.files).length).toBe(Object.keys(after.files).length)
  })
  it('protects references from a different slide using the same image and tag parts', () => {
    const files = unzipSync(two)
    const first = unzipSync(original)
    for (const key of [path, rel, tag, 'ppt/media/equation.png', 'ppt/media/equation.svg'])
      files[key] = first[key]!
    files['ppt/slides/slide2.xml'] = first[path]!
    files['ppt/slides/_rels/slide2.xml.rels'] = first[rel]!
    const after = edit(reopen(files)).deck
    expect(sources(reopen(after.files))).toEqual([[change.tex], [formula.tex]])
    expect(after.files['ppt/media/equation.png']).toEqual(png)
    expect(after.files['ppt/media/equation2.png']).toEqual(png2)
    expect(after.files['ppt/slides/slide2.xml']).toEqual(first[path])
    expect(after.files[tag]).toEqual(first[tag])
  })
  it('updates native image-fill shapes without converting or dropping them', () => {
    const files = unzipSync(original)
    const doc = readXml(files, path)
    const pic = nodes(doc, ns.p, 'pic')[0]!
    const sp = doc.createElementNS(ns.p, 'p:sp')
    const nv = sp.appendChild(doc.createElementNS(ns.p, 'p:nvSpPr'))
    nv.appendChild(nodes(pic, ns.p, 'cNvPr')[0]!)
    nv.appendChild(doc.createElementNS(ns.p, 'p:cNvSpPr'))
    nv.appendChild(nodes(pic, ns.p, 'nvPr')[0]!)
    const spPr = sp.appendChild(child(pic, ns.p, 'spPr')!)
    const fill = spPr.appendChild(doc.createElementNS(ns.a, 'a:blipFill'))
    const blip = fill.appendChild(nodes(pic, ns.a, 'blip')[0]!)
    blip.removeChild(child(blip, ns.a, 'extLst')!)
    pic.parentNode!.replaceChild(sp, pic)
    writeXml(files, path, doc)
    const after = edit(reopen(files)).deck
    expect(after.slides[0]?.equations[0]?.data.kind).toBe('fill')
    expect(text(after.files, path)).toContain('<a:blipFill>')
    expect(text(after.files, path)).not.toContain('<p:pic')
    expect(after.files['ppt/media/equation.png']).toEqual(png2)
  })
  it('refuses active, invalid, signed and oversized packages and never follows external links', () => {
    for (const extra of ['_xmlsignatures/sig1.xml', 'ppt/vbaProject.bin', '../bad.xml'])
      expect(() => reopen({ ...unzipSync(original), [extra]: png })).toThrow()
    const pkg = unzipSync(original)
    apply(pkg, path, (xml) => xml.replace('<p:sld ', '<!DOCTYPE sld><p:sld '))
    expect(() => reopen(pkg)).toThrow()
    const linked = unzipSync(original)
    apply(linked, rel, (xml) =>
      xml.replace(
        'Target="../media/equation.png"',
        'TargetMode="External" Target="https://example.invalid/a.png"',
      ),
    )
    expect(() => edit(reopen(linked))).toThrow(/safely/)
    expect(() => openDeck(new Uint8Array(64 * 1024 * 1024 + 1), 'huge')).toThrow(/64 MB/)
  })
})
