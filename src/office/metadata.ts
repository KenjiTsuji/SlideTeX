import { validFormula, type Formula, type Dimensions } from '../model'

export interface RecordData {
  v: 1
  formula: Formula
  natural: Dimensions
  kind: 'fill' | 'svg'
}

export interface NamedTag {
  key: string
  value: string
}
const key = 'SLIDETEX'
const CHUNK = 220
const MAX_PARTS = 256

// PowerPoint and VBA may normalize case in tags. Use upper-case hexadecimal
// over UTF-8, with bounded pieces for older hosts. The first tag contains
// a count so stale tail pieces can never affect shorter replacements.
export function encodeTags(data: RecordData): NamedTag[] {
  const bytes = new TextEncoder().encode(JSON.stringify(data))
  const hex = Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase()
  const parts = Math.ceil(hex.length / CHUNK)
  if (parts > MAX_PARTS) throw new Error('This equation is too long to save.')
  const tags = [{ key, value: String(parts) }]
  for (let i = 0; i < parts; i++) {
    tags.push({ key: `${key}_${i}`, value: hex.slice(i * CHUNK, (i + 1) * CHUNK) })
  }
  return tags
}

export function decodeTags(tags: NamedTag[]): RecordData | null {
  const map = new Map(tags.map((t) => [t.key.toUpperCase(), t.value]))
  if (!map.has(key)) return null
  const invalid = new Error('Could not read the SlideTeX data. The original shape is unchanged.')
  const parts = Number(map.get(key))
  if (!Number.isInteger(parts) || parts < 1 || parts > MAX_PARTS) throw invalid
  let hex = ''
  for (let i = 0; i < parts; i++) {
    const part = map.get(`${key}_${i}`)
    if (!part || part.length > CHUNK || !/^(?:[a-f0-9]{2})+$/i.test(part)) throw invalid
    hex += part
  }
  try {
    const bytes = Uint8Array.from(hex.match(/../g)!, (h) => parseInt(h, 16))
    const data = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))
    const { width, height } = data.natural
    if (
      data.v !== 1 ||
      !validFormula(data.formula) ||
      !['svg', 'fill'].includes(data.kind) ||
      !Number.isFinite(width) ||
      !Number.isFinite(height) ||
      width <= 0 ||
      height <= 0 ||
      width > 20000 ||
      height > 10000
    )
      throw invalid
    return data as RecordData
  } catch {
    throw invalid
  }
}

export function recordData(
  formula: Formula,
  { width, height }: Dimensions,
  kind: RecordData['kind'],
): RecordData {
  return { v: 1, formula, natural: { width, height }, kind }
}

export function writeTags(
  collection: { add(key: string, value: string): void; delete(key: string): void },
  data: RecordData,
  old: NamedTag[],
) {
  const next = encodeTags(data)
  const used = new Set(next.map((tag) => tag.key))
  for (const tag of old) {
    if (/^SLIDETEX_\d+$/i.test(tag.key) && !used.has(tag.key.toUpperCase()))
      collection.delete(tag.key)
  }
  for (const tag of next) collection.add(tag.key, tag.value)
}
