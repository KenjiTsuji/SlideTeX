import { strFromU8, unzipSync, type Unzipped } from 'fflate'
import type { Formula } from '../model'
import type { Artwork } from '../math/types'
import { decodeTags } from './metadata'
import { openDeck, saveCopy } from './deck'
import { ns, fileLimit, sizeError, parse } from './parts'

declare const __SLIDE_TEMPLATE__: string

export function createSlide(formula: Formula, art: Artwork, png: Uint8Array<ArrayBuffer>) {
  const template = Uint8Array.from(atob(__SLIDE_TEMPLATE__), (c) => c.charCodeAt(0))
  const deck = openDeck(template, 'SlideTeX.pptx')
  return saveCopy(deck, { slide: 1 }, formula, art, png, true).bytes
}

// Only read bounded tag parts. Never load pictures, relationships, embedded
// data, macros or any other content from a presentation the user drops in.
export function formulasFromSlides(bytes: Uint8Array): Formula[] {
  if (bytes.byteLength > fileLimit) throw new Error(sizeError)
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
    try {
      const doc = parse(xml)
      const tags = Array.from(doc.getElementsByTagNameNS(ns.p, 'tag'), (t) => ({
        key: t.getAttribute('name') || '',
        value: t.getAttribute('val') || '',
      }))
      const data = decodeTags(tags)
      if (data) result.push(data.formula)
    } catch {
      // A corrupt tag must not prevent recovery of other equations.
    }
  }
  if (!result.length) throw new Error('No SlideTeX equations were found in this file.')
  return result
}
