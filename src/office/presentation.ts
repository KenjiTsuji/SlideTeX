import { strToU8, strFromU8, unzipSync, zipSync, type Unzipped } from 'fflate'
import { lightInk, place, type Formula } from '../model'
import type { Artwork } from '../math/types'
import { decodeTags, encodeTags, recordData } from './metadata'

declare const __SLIDE_TEMPLATE__: string

const presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const svgExtension = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}'
const page = { width: 960, height: 540 }
const emu = (points: number) => Math.round(points * 12700)
const xml = (s: string) =>
  s
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;')

function inject(parts: Unzipped, name: string, before: string, content: string) {
  const source = strFromU8(parts[name]!)
  if (!source.includes(before)) throw new Error('Could not open the slide template.')
  parts[name] = strToU8(source.replace(before, () => content + before))
}

// DrawingML uses a PNG as the base blip and an SVG extension on capable
// clients. Keep the same p:tags payload as the native PowerPoint add-in.
export function createSlide(formula: Formula, art: Artwork, png: Uint8Array<ArrayBuffer>) {
  const parts = unzipSync(Uint8Array.from(atob(__SLIDE_TEMPLATE__), (c) => c.charCodeAt(0)))
  const { left, top, width, height } = place(art, page)
  const tags = encodeTags(recordData(formula, art, 'svg'))
  const tagXml = tags.map(({ key, value }) => `<p:tag name="${key}" val="${value}"/>`).join('')
  parts['ppt/tags/tag1.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:tagLst xmlns:p="${presentation}">${tagXml}</p:tagLst>`,
  )
  parts['ppt/media/equation.png'] = png
  parts['ppt/media/equation.svg'] = strToU8(art.svg)

  const shape = `<p:pic>
  <p:nvPicPr>
    <p:cNvPr id="2" name="SlideTeX" descr="${xml(formula.tex)}"/>
    <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
    <p:nvPr><p:custDataLst><p:tags r:id="rIdTex"/></p:custDataLst></p:nvPr>
  </p:nvPicPr>
  <p:blipFill>
    <a:blip r:embed="rIdPng"><a:extLst>
      <a:ext uri="${svgExtension}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/></a:ext>
    </a:extLst></a:blip>
    <a:stretch><a:fillRect/></a:stretch>
  </p:blipFill>
  <p:spPr>
    <a:xfrm><a:off x="${emu(left)}" y="${emu(top)}"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
</p:pic>`
  if (lightInk(formula.color)) {
    inject(
      parts,
      'ppt/slides/slide1.xml',
      '<p:spTree>',
      '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="202439"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>',
    )
  }
  inject(parts, 'ppt/slides/slide1.xml', '</p:spTree>', shape)
  inject(
    parts,
    'ppt/slides/_rels/slide1.xml.rels',
    '</Relationships>',
    `
<Relationship Id="rIdTex" Type="${relationships}/tags" Target="../tags/tag1.xml"/>
<Relationship Id="rIdPng" Type="${relationships}/image" Target="../media/equation.png"/>
<Relationship Id="rIdSvg" Type="${relationships}/image" Target="../media/equation.svg"/>`,
  )
  inject(
    parts,
    '[Content_Types].xml',
    '</Types>',
    '<Override PartName="/ppt/tags/tag1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/>',
  )
  return zipSync(parts, { level: 6 })
}

// Only read bounded tag parts. Never load pictures, relationships, embedded
// data, macros or any other content from a presentation the user drops in.
export function formulasFromSlides(bytes: Uint8Array): Formula[] {
  if (bytes.byteLength > 64 * 1024 * 1024) throw new Error('Choose a .pptx file up to 64 MB.')
  let budget = 2 * 1024 * 1024
  let count = 0
  let parts: Unzipped
  try {
    parts = unzipSync(bytes, {
      filter: ({ name, originalSize }) => {
        if (!/^ppt\/tags\/tag\d+\.xml$/i.test(name)) return false
        budget -= originalSize
        return originalSize > 0 && originalSize <= 65536 && budget >= 0 && ++count <= 200
      },
    })
  } catch {
    throw new Error('Could not open this PowerPoint file.')
  }
  const result: Formula[] = []
  for (const bytes of Object.values(parts)) {
    const xml = strFromU8(bytes)
    if (/<!DOCTYPE/i.test(xml)) continue
    const doc = new DOMParser().parseFromString(xml, 'application/xml')
    const tags = Array.from(doc.getElementsByTagNameNS(presentation, 'tag'), (t) => ({
      key: t.getAttribute('name') || '',
      value: t.getAttribute('val') || '',
    }))
    try {
      const data = decodeTags(tags)
      if (data) result.push(data.formula)
    } catch {
      // A corrupt tag must not prevent recovery of other equations.
    }
  }
  if (!result.length) throw new Error('No SlideTeX equations were found in this file.')
  return result
}
