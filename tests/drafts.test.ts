import { expect, it } from 'vitest'
import { initial, type Formula } from '../src/model'
import { Drafts } from '../src/office/session'
import { recordData } from '../src/office/metadata'
import type { Selection } from '../src/office/host'

function selection(id: string, formula: Formula = initial): Selection {
  const target = {
    slideId: id,
    shapeId: '2',
    data: recordData(formula, { width: 240, height: 90 }, 'fill'),
  }
  return { slideId: id, target, multiple: false }
}

it('distinguishes duplicate shape IDs on two slides and restores incomplete drafts', () => {
  const drafts = new Drafts()
  const a = selection('1'),
    b = selection('2')
  const local = { ...initial, tex: '\\frac{x}{' }
  const next = drafts.switchTo({ selection: a, formula: local, issue: '' }, b)
  expect(next.formula).toEqual(initial)
  expect(drafts.switchTo(next, a).formula).toEqual(local)
})

it('refuses to silently edit over a collaborator’s changed formula', () => {
  const drafts = new Drafts()
  const local = { ...initial, tex: 'y' }
  const next = drafts.switchTo(
    { selection: selection('1'), formula: local, issue: '' },
    selection('1', { ...initial, tex: 'x' }),
  )
  expect(next.issue).toContain('changed elsewhere')
  expect(next.formula).toEqual(local)
})
