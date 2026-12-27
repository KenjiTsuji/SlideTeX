import { expect, it } from 'vitest'
import {
  decodeTags,
  encodeTags,
  recordData,
  writeTags,
  type NamedTag,
} from '../src/office/metadata'
import { initial, MAX_LENGTH, place } from '../src/model'

const natural = { width: 200, height: 40 }
const data = recordData({ ...initial, tex: '\\Gamma + \\gamma \\text{質量😀}' }, natural, 'fill')

it('keeps case, Unicode and multiline TeX through normalized Office tags', () => {
  const tags = encodeTags(data)
  expect(tags.length).toBeGreaterThan(1)
  expect(
    decodeTags(
      tags
        .map(({ key, value }) => ({ key: key.toLowerCase(), value: value.toUpperCase() }))
        .reverse(),
    ),
  ).toEqual(data)
})
it('replaces only its own tags and cleans up chunks on shortening', () => {
  const old = [
    ...encodeTags({ ...data, formula: { ...initial, tex: '音'.repeat(MAX_LENGTH) } }),
    { key: 'EXTERNAL', value: 'ok' },
  ]
  const map = new Map(old.map((t) => [t.key, t.value]))
  writeTags({ add: (k, v) => map.set(k, v), delete: (k) => map.delete(k) }, data, old)
  expect(map.get('EXTERNAL')).toBe('ok')
  expect(map.size).toBe(encodeTags(data).length + 1)
})
it('distinguishes other shapes from broken or unsupported metadata', () => {
  expect(decodeTags([])).toBeNull()
  const tags: NamedTag[] = encodeTags(data)
  expect(() => decodeTags(tags.slice(0, -1))).toThrow()
  expect(() =>
    decodeTags(encodeTags({ ...data, formula: { ...initial, color: 'url(bad)' } })),
  ).toThrow()
  expect(() => decodeTags(encodeTags({ ...data, natural: { width: 2, height: 0 } }))).toThrow()
})
it('centers new art and respects manual scaling and positioning on updates', () => {
  const page = { width: 960, height: 540 }
  expect(place(natural, page)).toEqual({ left: 380, top: 250, ...natural })
  const frame = { left: 100, top: 50, width: 300, height: 60 }
  expect(place({ width: 100, height: 60 }, page, { frame, natural })).toEqual({
    left: 175,
    top: 35,
    width: 150,
    height: 90,
  })
  expect(place({ width: 5000, height: 20 }, page).width).toBeLessThan(page.width)
})
