import { useState } from 'react'
import { sameFormula, type Formula } from '../model'
import { openDeck, type Deck, type Destination } from '../office/deck'
import { savePresentation } from '../export'
import type { Artwork } from '../math/types'
import { draftKey, type OpenFile } from './Deck'

export function useDeck(formula: Formula, select: (formula: Formula) => void) {
  const [file, setFile] = useState<OpenFile>()
  const [picker, setPicker] = useState<Pick<OpenFile, 'deck' | 'drafts'>>()
  const [version, setVersion] = useState(0)

  function rememberDraft() {
    const drafts = new Map(file?.drafts)
    if (!file) return drafts
    const { deck, target } = file
    const saved = deck.slides[target.slide - 1]?.equations.find(
      (item) => item.shapeId === target.shapeId,
    )?.data.formula
    if (saved ? !sameFormula(formula, saved) : formula.tex.trim())
      drafts.set(draftKey(target), formula)
    else drafts.delete(draftKey(target))
    return drafts
  }
  function activate(
    deck: Deck,
    target: Destination,
    source?: Formula,
    drafts = new Map<string, Formula>(),
  ) {
    if (deck !== file?.deck) setVersion((v) => v + 1)
    setFile({ deck, target, drafts })
    setPicker(undefined)
    select(source ?? formula)
  }
  function open(bytes: Uint8Array, filename: string) {
    const deck = openDeck(bytes, filename)
    const choices = deck.slides.flatMap(({ number, equations }) =>
      equations.map(({ shapeId, data }) => ({
        target: { slide: number, shapeId },
        source: data.formula,
      })),
    )
    if (choices.length === 1) {
      activate(deck, choices[0]!.target, choices[0]!.source)
      return true
    }
    setPicker({ deck, drafts: new Map() })
    return false
  }
  function add() {
    if (!file) return
    const target = { slide: file.target.slide }
    const drafts = rememberDraft()
    drafts.delete(draftKey(target))
    setFile({ deck: file.deck, target, drafts })
  }
  async function save(art: Artwork) {
    if (!file) throw new Error('Open a presentation first.')
    const { deck, target, drafts } = file
    const copy = await savePresentation(deck, target, formula, art)
    const remaining = new Map(drafts)
    remaining.delete(draftKey(target))
    setFile({ ...copy, drafts: remaining })
    return `Saved a copy with ${target.shapeId ? 'changes to' : 'a new equation on'} slide ${target.slide}`
  }
  return {
    file,
    open,
    add,
    save,
    context: file ? version + ':' + draftKey(file.target) : undefined,
    change: () => file && setPicker({ deck: file.deck, drafts: rememberDraft() }),
    detach: () => setFile(undefined),
    picker: picker && {
      ...picker,
      pick: (dest: Destination, source?: Formula) =>
        activate(picker.deck, dest, source, picker.drafts),
      close: () => setPicker(undefined),
    },
  }
}
