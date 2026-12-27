import { useEffect, useState } from 'react'
import {
  Bookmark,
  ChevronDown,
  FolderOpen,
  History,
  LayoutGrid,
  Trash2,
  ChevronUp,
} from 'lucide-react'
import { initial, sameFormula, validFormula, type Formula } from '../model'
import { templates, categories } from '../templates'
import { makeArtwork, svgUrl } from '../math/artwork'
import { cached, render } from '../math/client'
import { IconButton } from './Controls'

const storageKey = 'slidetex.library.1'
export type ListType = 'templates' | 'favorites' | 'history'
interface LibraryData {
  history: Formula[]
  favorites: Formula[]
}
function readStorage(): LibraryData {
  try {
    const saved = JSON.parse(localStorage.getItem(storageKey) || 'null')
    if (Array.isArray(saved?.history) && Array.isArray(saved?.favorites)) {
      return {
        history: saved.history.filter(validFormula).slice(0, 24),
        favorites: saved.favorites.filter(validFormula).slice(0, 60),
      }
    }
  } catch {
    /* Private browsing can disable storage. Keep an in-memory library. */
  }
  return { history: [], favorites: [] }
}

export function useLibrary() {
  const [items, setItems] = useState(readStorage)
  useEffect(() => {
    try {
      if (items.history.length + items.favorites.length === 0) localStorage.removeItem(storageKey)
      else localStorage.setItem(storageKey, JSON.stringify(items))
    } catch {
      /* The current session still works when storage is blocked. */
    }
  }, [items])
  function toggle(formula: Formula) {
    setItems((prev) => {
      const rest = prev.favorites.filter((f) => !sameFormula(formula, f))
      return {
        ...prev,
        favorites: rest.length !== prev.favorites.length ? rest : [formula, ...rest].slice(0, 60),
      }
    })
  }
  function remember(formula: Formula) {
    if (!validFormula(formula)) return
    setItems((prev) => ({
      ...prev,
      history: [formula, ...prev.history.filter((f) => !sameFormula(formula, f))].slice(0, 24),
    }))
  }
  return { items, toggle, remember, clear: () => setItems((prev) => ({ ...prev, history: [] })) }
}

export function MiniFormula({ formula }: { formula: Formula }) {
  const { tex, display } = formula
  const [result, setResult] = useState(() => cached(tex, display))
  useEffect(() => {
    let active = true
    void render(tex, display).then((result) => {
      if (active) setResult(result)
    })
    return () => {
      active = false
    }
  }, [tex, display])
  if (!result) return <span className="mini-loader" />
  if ('error' in result) return <code>{tex.slice(0, 60)}</code>
  const preview = makeArtwork(result.image, { ...formula, size: 16, color: initial.color })
  return <img src={svgUrl(preview.svg)} alt="" style={{ width: (preview.width * 4) / 3 + 'px' }} />
}

interface Props {
  pick: (formula: Formula, keepStyle?: boolean) => void
  openFile: () => void
  library: ReturnType<typeof useLibrary>
  tab: ListType
  setTab: (tab: ListType) => void
  compact?: boolean
}

export function Library({ pick, openFile, library, tab, setTab, compact }: Props) {
  const [filter, setFilter] = useState('')
  const [all, setAll] = useState(false)
  const [deleting, setDeleting] = useState(false)
  const list =
    tab === 'templates'
      ? templates
          .filter((t) => !filter || t.category === filter)
          .map((t) => ({ title: t.title, formula: { ...initial, tex: t.tex } }))
      : library.items[tab].map((formula) => ({
          title: formula.tex.replace(/\s+/g, ' ').trim(),
          formula,
        }))
  const visible = all || compact ? list : list.slice(0, 8)
  const favorites = library.items.favorites
  return (
    <section className="library" aria-label="Equation library">
      <div className="library-top">
        <div className="library-tabs" role="group" aria-label="Library sections">
          <button
            type="button"
            aria-pressed={tab === 'templates'}
            onClick={() => setTab('templates')}
          >
            <LayoutGrid />
            Templates
          </button>
          <button
            type="button"
            aria-pressed={tab === 'favorites'}
            onClick={() => setTab('favorites')}
          >
            <Bookmark />
            Favorites
          </button>
          <button type="button" aria-pressed={tab === 'history'} onClick={() => setTab('history')}>
            <History />
            History
          </button>
        </div>
        {tab === 'templates' && (
          <div className="category-select">
            <select
              aria-label="Category"
              value={filter}
              onChange={(e) => {
                setFilter(e.target.value)
                setAll(false)
              }}
            >
              <option value="">All categories</option>
              {categories.map((cat) => (
                <option key={cat}>{cat}</option>
              ))}
            </select>
            <ChevronDown />
          </div>
        )}
        {tab === 'history' && (
          <div className="history-actions">
            <button type="button" className="text-button" onClick={openFile}>
              <FolderOpen />
              Import from PPTX
            </button>
            {list.length > 0 && (
              <button
                type="button"
                className="text-button"
                onClick={() => {
                  if (deleting) library.clear()
                  setDeleting(!deleting)
                }}
              >
                <Trash2 />
                {deleting ? 'Clear all' : 'Clear history'}
              </button>
            )}
            {deleting && list.length > 0 && (
              <button type="button" className="text-button" onClick={() => setDeleting(false)}>
                Cancel
              </button>
            )}
          </div>
        )}
      </div>
      {list.length > 0 ? (
        <div className="cards">
          {visible.map(({ title, formula }) => {
            const selected = favorites.some((f) => sameFormula(f, formula))
            return (
              <article className="template" key={JSON.stringify(formula)}>
                <button
                  type="button"
                  className="use-template"
                  title={formula.tex}
                  onClick={() => pick(formula, tab === 'templates')}
                >
                  <span className="template-name">{title}</span>
                  <span className="mini">
                    <MiniFormula formula={formula} />
                  </span>
                </button>
                <IconButton
                  className={'mark' + (selected ? ' marked' : '')}
                  label={title + (selected ? ' — Remove from favorites' : ' — Add to favorites')}
                  aria-pressed={selected}
                  onClick={() => library.toggle(formula)}
                >
                  <Bookmark fill={selected ? 'currentColor' : 'none'} />
                </IconButton>
              </article>
            )
          })}
        </div>
      ) : (
        <p className="list-empty">
          {tab === 'history'
            ? 'Your last 24 inserted, updated or exported equations will appear here on this device.'
            : 'Bookmark an equation to keep it here.'}
        </p>
      )}
      {!compact && list.length > 8 && (
        <button className="more-templates" type="button" onClick={() => setAll(!all)}>
          {all ? 'Show less' : `Show all ${list.length}`}
          {all ? <ChevronUp /> : <ChevronDown />}
        </button>
      )}
    </section>
  )
}
