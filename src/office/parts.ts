import { strToU8, unzipSync, zipSync, type Unzipped, type Zippable } from 'fflate'

export const ns = {
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  asvg: 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
}

const MB = 1024 * 1024
export const fileLimit = 64 * MB
export const sizeError = 'Choose a .pptx file up to 64 MB.'
const unsupported = 'Choose an unsigned, unencrypted .pptx file without macros.'
const invalid = 'Could not read the structure of this PowerPoint file.'

// Keep the original parts immutable. Images and embedded objects are opaque
// bytes. We never display or execute them or fetch a relationship target.
export function unpack(bytes: Uint8Array): Unzipped {
  if (bytes.byteLength > fileLimit) throw new Error(sizeError)
  const seen = new Set<string>()
  let total = 0
  let error = invalid
  let files: Unzipped
  try {
    files = unzipSync(bytes, {
      filter({ name, size, originalSize }) {
        const lower = name.toLowerCase()
        if (lower.startsWith('_xmlsignatures/') || lower.endsWith('/vbaproject.bin')) {
          error = unsupported
          throw new Error(error)
        }
        if (
          !name ||
          name.length > 512 ||
          /[\\:\x00-\x1f]/.test(name) ||
          /(^|\/)(\.{1,2}|__proto__|constructor|prototype)(\/|$)/i.test(name) ||
          name.startsWith('/') ||
          name.includes('//') ||
          seen.has(lower)
        )
          throw new Error(invalid)
        seen.add(lower)
        total += Math.max(size, originalSize)
        if (seen.size > 8192 || total > 160 * MB || !Number.isSafeInteger(total)) {
          error = 'This presentation is too large to edit here. Try a smaller copy.'
          throw new Error(error)
        }
        return !name.endsWith('/')
      },
    })
  } catch {
    throw new Error(error)
  }
  const types = readXml(files, '[Content_Types].xml')
  const pptx = nodes(types, ns.ct, 'Override').some(
    (el) =>
      el.getAttribute('PartName') === '/ppt/presentation.xml' &&
      el.getAttribute('ContentType') ===
        'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  )
  if (!pptx) throw new Error(unsupported)
  return files
}

export function pack(files: Unzipped) {
  const entries: Zippable = Object.create(null)
  for (const [name, bytes] of Object.entries(files)) {
    // Recompressing video, PNGs and embedded Office files is slow and rarely saves space.
    entries[name] = [bytes, { level: /\.(xml|rels|svg|vml)$/i.test(name) ? 6 : 0 }]
  }
  const data = zipSync(entries)
  if (data.length > fileLimit)
    throw new Error('The edited copy exceeds 64 MB. Try a smaller presentation.')
  return data
}

export function parse(xml: string): Document {
  if (/<!DOCTYPE/i.test(xml)) throw new Error(invalid)
  const doc = new DOMParser().parseFromString(xml, 'application/xml')
  if (!doc.documentElement || doc.getElementsByTagName('parsererror').length)
    throw new Error(invalid)
  return doc
}

export function readXml(parts: Unzipped, name: string) {
  const bytes = parts[name]
  if (!bytes || bytes.length > 12 * MB) throw new Error(invalid)
  return parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))
}

export function writeXml(parts: Unzipped, name: string, doc: Document) {
  const body = new XMLSerializer().serializeToString(doc.documentElement)
  parts[name] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body)
}

export const nodes = (parent: Element | Document, namespace: string, name: string) =>
  Array.from(parent.getElementsByTagNameNS(namespace, name))

export function child(
  parent: Node | undefined,
  namespace: string,
  name: string,
): Element | undefined {
  if (!parent) return
  return Array.from(parent.childNodes).find(
    (node): node is Element =>
      node.nodeType === 1 &&
      (node as Element).namespaceURI === namespace &&
      (node as Element).localName === name,
  )
}

export function element(
  doc: Document,
  namespace: string,
  name: string,
  attrs: Record<string, string> = {},
) {
  const item = doc.createElementNS(namespace, name)
  for (const [key, value] of Object.entries(attrs)) item.setAttribute(key, value)
  return item
}

export const relPath = (owner: string) => owner.replace(/([^/]+)$/, '_rels/$1.rels')

// A relationship points to a part in the package. This resolves dot segments
// against the *owning part*, without involving the local filesystem.
export function targetPath(owner: string, rel: Element | undefined, type?: string) {
  const target = rel?.getAttribute('Target')
  if (
    !target ||
    rel?.getAttribute('TargetMode') === 'External' ||
    (type && rel?.getAttribute('Type') !== ns.r + '/' + type) ||
    /[\\:?#]/.test(target) ||
    target.startsWith('//')
  )
    return
  const url = new URL(target, 'https://package.invalid/' + owner)
  if (url.hostname === 'package.invalid') return url.pathname.slice(1)
}

export function relationships(doc: Document) {
  const byId = new Map<string, Element>()
  for (const rel of nodes(doc, ns.rel, 'Relationship')) {
    const id = rel.getAttribute('Id')
    if (!id || byId.has(id)) throw new Error(invalid)
    byId.set(id, rel)
  }
  return byId
}

export function references(files: Unzipped) {
  const count = new Map<string, number>()
  for (const name of Object.keys(files)) {
    if (!name.endsWith('.rels')) continue
    const owner = name.replace(/(^|\/)_rels\/([^/]*)\.rels$/, '$1$2')
    for (const rel of nodes(readXml(files, name), ns.rel, 'Relationship')) {
      const path = targetPath(owner, rel)?.toLowerCase()
      if (path) count.set(path, (count.get(path) ?? 0) + 1)
    }
  }
  return count
}
