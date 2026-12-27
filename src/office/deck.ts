import { strToU8, type Unzipped } from 'fflate'
import { lightInk, place, type Dimensions, type Formula, type Frame } from '../model'
import type { Artwork } from '../math/types'
import { decodeTags, encodeTags, recordData, type RecordData } from './metadata'
import {
  child,
  element,
  nodes,
  ns,
  pack,
  parse,
  readXml,
  references,
  relationships,
  relPath,
  targetPath,
  unpack,
  writeXml,
} from './parts'

export interface Equation {
  shapeId: string
  data: RecordData
}
export interface SlideInfo {
  number: number
  title: string
  path: string
  equations: Equation[]
}
export interface Deck {
  name: string
  files: Unzipped
  slides: SlideInfo[]
  size: Dimensions
}
export interface Destination {
  slide: number
  shapeId?: string
}

const presentation = 'ppt/presentation.xml'
const typesPath = '[Content_Types].xml'
const emu = (points: number) => String(Math.round(points * 12700))
const points = (node: Element | undefined, attr: string) =>
  Number(node?.getAttribute(attr) ?? NaN) / 12700
const invalid = 'This slide cannot be edited safely. The original presentation is unchanged.'
const tagType = 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml'
const svgExtension = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}'

function shapeInfo(shape: Element) {
  const kind = shape.localName === 'sp' ? 'nvSpPr' : 'nvPicPr'
  const nv = child(shape, ns.p, kind)
  const props = child(nv, ns.p, 'cNvPr')
  const custom = child(child(nv, ns.p, 'nvPr'), ns.p, 'custDataLst')
  const tags = child(custom, ns.p, 'tags')
  return { props, tags, id: props?.getAttribute('id') }
}

function shapes(doc: Document) {
  return nodes(doc, ns.p, '*').filter((n) => n.localName === 'sp' || n.localName === 'pic')
}

function slideInfo(files: Unzipped, path: string, number: number): SlideInfo {
  const doc = readXml(files, path)
  if (doc.documentElement.namespaceURI !== ns.p || doc.documentElement.localName !== 'sld')
    throw new Error(invalid)
  const equations: Equation[] = []
  const rels = relationships(readXml(files, relPath(path)))
  let title = ''
  let firstText = ''
  for (const shape of shapes(doc)) {
    const { id, tags } = shapeInfo(shape)
    if (!tags || !id) {
      if (!title && shape.localName === 'sp') {
        const value = nodes(shape, ns.a, 't')
          .map((n) => n.textContent)
          .join(' ')
          .trim()
          .slice(0, 130)
        firstText ||= value
        const type = nodes(shape, ns.p, 'ph')[0]?.getAttribute('type')
        if (type === 'title' || type === 'ctrTitle') title = value
      }
      continue
    }
    const part = targetPath(path, rels.get(tags.getAttributeNS(ns.r, 'id') ?? ''), 'tags')
    if (
      !part ||
      !/^ppt\/tags\/[^/]+\.xml$/i.test(part) ||
      !files[part] ||
      files[part].length > 256 * 1024
    )
      continue
    try {
      const data = decodeTags(
        nodes(readXml(files, part), ns.p, 'tag').map((tag) => ({
          key: tag.getAttribute('name') || '',
          value: tag.getAttribute('val') || '',
        })),
      )
      if (data) equations.push({ shapeId: id, data })
    } catch {
      // Skip damaged source data on one shape without hiding other equations.
    }
  }
  const name = nodes(doc, ns.p, 'cSld')[0]?.getAttribute('name')
  return {
    path,
    number,
    title: title || firstText || (name === 'Slide ' + number ? '' : name || ''),
    equations,
  }
}

// The order in p:sldIdLst is the visible order. It can be very different
// from both the numeric filenames and the order in the ZIP directory.
export function openDeck(bytes: Uint8Array, name: string): Deck {
  const files = unpack(bytes)
  const doc = readXml(files, presentation)
  const rels = relationships(readXml(files, relPath(presentation)))
  const sizeNode = child(doc.documentElement, ns.p, 'sldSz')
  const size = { width: points(sizeNode, 'cx'), height: points(sizeNode, 'cy') }
  if (!(size.width > 0 && size.width <= 4032 && size.height > 0 && size.height <= 4032))
    throw new Error(invalid)
  const list = child(doc.documentElement, ns.p, 'sldIdLst')
  if (!list) throw new Error('Choose a presentation with at least one slide.')
  const visited = new Set<string>()
  const slides = nodes(list, ns.p, 'sldId').map((item, i) => {
    const path = targetPath(presentation, rels.get(item.getAttributeNS(ns.r, 'id') ?? ''), 'slide')
    if (!path || !/^ppt\/slides\/[^/]+\.xml$/.test(path) || visited.has(path))
      throw new Error(invalid)
    visited.add(path)
    return slideInfo(files, path, i + 1)
  })
  if (!slides.length) throw new Error('Choose a presentation with at least one slide.')
  return { name, slides, files, size }
}

function getFrame(transform: Element): Frame {
  const off = child(transform, ns.a, 'off')
  const ext = child(transform, ns.a, 'ext')
  const frame = {
    left: points(off, 'x'),
    top: points(off, 'y'),
    width: points(ext, 'cx'),
    height: points(ext, 'cy'),
  }
  if (!Object.values(frame).every(Number.isFinite) || frame.width <= 0 || frame.height <= 0)
    throw new Error(invalid)
  return frame
}

function setFrame(transform: Element, frame: Frame) {
  const { left, top, width, height } = frame
  const off = child(transform, ns.a, 'off')!
  const ext = child(transform, ns.a, 'ext')!
  off.setAttribute('x', emu(left))
  off.setAttribute('y', emu(top))
  ext.setAttribute('cx', emu(width))
  ext.setAttribute('cy', emu(height))
}

function addPicture(doc: Document) {
  const tree = nodes(doc, ns.p, 'spTree')[0]
  if (!tree) throw new Error(invalid)
  const ids = new Set(nodes(doc, ns.p, 'cNvPr').map((n) => n.getAttribute('id')))
  let id = 2
  while (ids.has(String(id))) id++
  const pic = parse(`<p:pic xmlns:p="${ns.p}" xmlns:a="${ns.a}" xmlns:r="${ns.r}">
    <p:nvPicPr>
      <p:cNvPr id="${id}" name="SlideTeX ${id}"/>
      <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
      <p:nvPr><p:custDataLst><p:tags/></p:custDataLst></p:nvPr>
    </p:nvPicPr>
    <p:blipFill>
      <a:blip/>
      <a:stretch><a:fillRect/></a:stretch>
    </p:blipFill>
    <p:spPr>
      <a:xfrm><a:off/><a:ext/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:ln><a:noFill/></a:ln>
    </p:spPr>
  </p:pic>`)
  const shape = doc.importNode(pic.documentElement, true)
  tree.insertBefore(shape, child(tree, ns.p, 'extLst') || null)
  return shape
}

function svgFor(doc: Document, blip: Element) {
  const saved = nodes(blip, ns.asvg, 'svgBlip')[0]
  if (saved) return saved
  const list = child(blip, ns.a, 'extLst') || blip.appendChild(element(doc, ns.a, 'a:extLst'))
  const ext = list.appendChild(element(doc, ns.a, 'a:ext', { uri: svgExtension }))
  return ext.appendChild(element(doc, ns.asvg, 'asvg:svgBlip'))
}

type Asset = 'tags' | 'png' | 'svg'

// A pasted picture may share both the slide relationship and the underlying
// media part with other pictures. Only overwrite a part if both are exclusive.
function assetWriter(files: Unzipped, path: string, slide: Document, editing: boolean) {
  const rels = readXml(files, relPath(path))
  const byId = relationships(rels)
  const counts = editing ? references(files) : new Map<string, number>()
  const types = readXml(files, typesPath)
  const names = new Set(Object.keys(files).map((name) => name.toLowerCase()))
  const uses = new Map<string, number>()
  for (const el of Array.from(slide.getElementsByTagName('*'))) {
    for (const attr of Array.from(el.attributes)) {
      if (attr.namespaceURI === ns.r) uses.set(attr.value, (uses.get(attr.value) ?? 0) + 1)
    }
  }
  function freshPath(kind: Asset) {
    for (let i = 1; ; i++) {
      const name =
        kind === 'tags' ? `ppt/tags/tag${i}.xml` : `ppt/media/equation${i === 1 ? '' : i}.${kind}`
      if (names.has(name.toLowerCase())) continue
      names.add(name.toLowerCase())
      return name
    }
  }
  function link(anchor: Element, kind: Asset) {
    const attr = kind === 'tags' ? 'id' : 'embed'
    const relationType = kind === 'tags' ? 'tags' : 'image'
    const id = anchor.getAttributeNS(ns.r, attr) || ''
    const old = byId.get(id)
    const oldPart = targetPath(path, old, relationType)
    if (anchor.hasAttributeNS(ns.r, 'link') || (id && !oldPart)) throw new Error(invalid)
    const exclusive = old && uses.get(id) === 1
    const expectedPath =
      kind === 'tags'
        ? /^ppt\/tags\/[^/]+\.xml$/i
        : new RegExp('^ppt/media/[^/]+\\.' + kind + '$', 'i')
    if (
      exclusive &&
      oldPart &&
      expectedPath.test(oldPart) &&
      counts.get(oldPart.toLowerCase()) === 1
    )
      return { part: oldPart, oldPart }

    const part = freshPath(kind)
    const dest = '../' + part.slice('ppt/'.length)
    if (exclusive) old.setAttribute('Target', dest)
    else {
      const base = { tags: 'rIdTex', png: 'rIdPng', svg: 'rIdSvg' }[kind]
      let fresh = base
      for (let i = 2; byId.has(fresh); i++) fresh = base + i
      const rel = element(rels, ns.rel, 'Relationship', {
        Id: fresh,
        Type: ns.r + '/' + relationType,
        Target: dest,
      })
      rels.documentElement.appendChild(rel)
      byId.set(fresh, rel)
      anchor.setAttributeNS(ns.r, 'r:' + attr, fresh)
    }
    const mime = kind === 'tags' ? tagType : kind === 'svg' ? 'image/svg+xml' : 'image/png'
    if (
      kind === 'tags' ||
      !nodes(types, ns.ct, 'Default').some(
        (el) =>
          el.getAttribute('Extension')?.toLowerCase() === kind &&
          el.getAttribute('ContentType') === mime,
      )
    ) {
      types.documentElement.appendChild(
        element(types, ns.ct, 'Override', {
          PartName: '/' + part,
          ContentType: mime,
        }),
      )
    }
    return { part, oldPart }
  }
  return {
    link,
    finish() {
      writeXml(files, relPath(path), rels)
      writeXml(files, typesPath, types)
    },
  }
}

function setTags(files: Unzipped, location: { part: string; oldPart?: string }, data: RecordData) {
  const doc = location.oldPart
    ? readXml(files, location.oldPart)
    : parse(`<p:tagLst xmlns:p="${ns.p}"/>`)
  for (const old of nodes(doc, ns.p, 'tag')) {
    if (/^SLIDETEX(?:_\d+)?$/i.test(old.getAttribute('name') ?? ''))
      old.parentNode!.removeChild(old)
  }
  for (const { key, value } of encodeTags(data))
    doc.documentElement.appendChild(element(doc, ns.p, 'p:tag', { name: key, val: value }))
  writeXml(files, location.part, doc)
}

export function saveCopy(
  deck: Deck,
  destination: Destination,
  formula: Formula,
  art: Artwork,
  png: Uint8Array<ArrayBuffer>,
  blank = false,
) {
  const info = deck.slides[destination.slide - 1]
  if (!info) throw new Error(invalid)
  const { path } = info
  const files = { ...deck.files }
  const doc = readXml(files, path)
  const { shapeId } = destination
  const old = info.equations.find((eq) => eq.shapeId === shapeId)
  const found = shapeId ? shapes(doc).filter((shape) => shapeInfo(shape).id === shapeId) : []
  if (shapeId && (!old || found.length !== 1)) throw new Error(invalid)
  const shape = found[0] || addPicture(doc)
  const { props, tags, id } = shapeInfo(shape)
  const geometry = child(shape, ns.p, 'spPr')
  const transform = child(geometry, ns.a, 'xfrm')
  const picture = shape.localName === 'pic'
  const fill = picture ? child(shape, ns.p, 'blipFill') : child(geometry, ns.a, 'blipFill')
  const blip = child(fill, ns.a, 'blip')
  if (!props || !tags || !id || !transform || !blip) throw new Error(invalid)
  const frame = place(
    art,
    deck.size,
    old ? { frame: getFrame(transform), natural: old.data.natural } : undefined,
  )
  setFrame(transform, frame)
  const description = props.getAttribute('descr')
  if (
    !description ||
    description.replace(/\s+/g, ' ') === old?.data.formula.tex.replace(/\s+/g, ' ')
  ) {
    props.setAttribute('descr', formula.tex.replace(/[\x00-\x1f]/g, ' '))
  }
  // Only the blank one-slide export has an automatic background. Never
  // replace a user's slide background to suit a new foreground color.
  if (blank && lightInk(formula.color)) {
    const content = nodes(doc, ns.p, 'cSld')[0]!
    const bg = parse(`<p:bg xmlns:p="${ns.p}" xmlns:a="${ns.a}"><p:bgPr>
      <a:solidFill><a:srgbClr val="202439"/></a:solidFill><a:effectLst/>
    </p:bgPr></p:bg>`)
    content.insertBefore(doc.importNode(bg.documentElement, true), child(content, ns.p, 'spTree')!)
  }
  const assets = assetWriter(files, path, doc, !!old)
  const data = recordData(formula, art, picture ? 'svg' : 'fill')
  files[assets.link(blip, 'png').part] = png
  if (picture || nodes(blip, ns.asvg, 'svgBlip').length)
    files[assets.link(svgFor(doc, blip), 'svg').part] = strToU8(art.svg)
  setTags(files, assets.link(tags, 'tags'), data)
  assets.finish()
  writeXml(files, path, doc)
  const slides = deck.slides.slice()
  slides[info.number - 1] = slideInfo(files, path, info.number)
  const next = { ...deck, files, slides }
  return { deck: next, bytes: pack(files), target: { slide: info.number, shapeId: id } }
}
