import { useState } from 'react'
import { ChevronDown, FileSliders, Plus, Search, X } from 'lucide-react'
import type { Deck, Destination } from '../office/deck'
import type { Formula } from '../model'
import { Dialog, IconButton } from './Controls'
import { MiniFormula } from './Library'

export type OpenFile = {
  deck: Deck
  target: Destination
  drafts: Map<string, Formula>
}
export function draftKey(target: Destination) {
  return target.slide + '/' + (target.shapeId ?? 'add')
}

export function DeckBar({
  file,
  change,
  detach,
}: {
  file: OpenFile
  change: () => void
  detach: () => void
}) {
  const { deck, target } = file
  return (
    <div className="deck-bar">
      <FileSliders />
      <div className="deck-title">
        <strong title={deck.name}>{deck.name}</strong>
        <span>{target.shapeId ? 'Editing equation' : 'Adding equation'}</span>
      </div>
      <button
        type="button"
        className="button secondary"
        aria-label="Choose a slide or equation"
        onClick={change}
      >
        Slide {target.slide} of {deck.slides.length}
        <ChevronDown />
      </button>
      <IconButton label="Close presentation and keep this equation" onClick={detach}>
        <X />
      </IconButton>
    </div>
  )
}

export function DeckPicker({
  deck,
  drafts,
  pick,
  close,
}: {
  deck: Deck
  drafts: Map<string, Formula>
  pick: (target: Destination, source?: Formula) => void
  close: () => void
}) {
  const [filter, setFilter] = useState('')
  const [limit, setLimit] = useState(12)
  const term = filter.trim().toLowerCase()
  const matches = deck.slides.filter(
    ({ number, title, equations }) =>
      !term ||
      `slide ${number} ${title}`.toLowerCase().includes(term) ||
      equations.some((eq) => eq.data.formula.tex.toLowerCase().includes(term)),
  )
  return (
    <Dialog title="Choose a slide or equation" close={close}>
      <div className="slide-picker">
        <p className="deck-label">{deck.name}</p>
        <p>
          Choose an equation to edit, or add one to a slide. Saving creates a copy of the
          presentation.
        </p>
        {deck.slides.length > 4 && (
          <label className="filter-slides">
            <Search />
            <input
              type="search"
              aria-label="Find a slide"
              placeholder="Slide number, title or LaTeX"
              value={filter}
              onChange={(e) => {
                setFilter(e.target.value)
                setLimit(12)
              }}
            />
          </label>
        )}
        {matches.slice(0, limit).map(({ number, title, equations }) => {
          const add = { slide: number }
          const draft = drafts.get(draftKey(add))
          return (
            <section key={number} className="slide-choice">
              <div className="slide-row">
                <h3>
                  Slide {number}
                  {!!title && <span title={title}>{title}</span>}
                </h3>
                <button
                  type="button"
                  className="text-button"
                  aria-label={`Add equation to slide ${number}`}
                  onClick={() => pick(add, draft)}
                >
                  <Plus />
                  {draft ? 'Resume draft' : 'Add equation'}
                </button>
              </div>
              {!!equations.length && (
                <div className="imported">
                  {equations.map(({ shapeId, data }, i) => {
                    const dest = { slide: number, shapeId }
                    const source = drafts.get(draftKey(dest))
                    const formula = source ?? data.formula
                    return (
                      <button
                        type="button"
                        key={shapeId}
                        aria-label={`Edit equation ${i + 1} on slide ${number}`}
                        title={formula.tex}
                        onClick={() => pick(dest, formula)}
                      >
                        <MiniFormula formula={formula} />
                        {source && <span className="draft-label">Draft</span>}
                      </button>
                    )
                  })}
                </div>
              )}
            </section>
          )
        })}
        {!matches.length && <p className="no-results">No matching slides</p>}
        {matches.length > limit && (
          <button type="button" className="text-button" onClick={() => setLimit(limit + 12)}>
            Show more slides <ChevronDown />
          </button>
        )}
      </div>
    </Dialog>
  )
}
