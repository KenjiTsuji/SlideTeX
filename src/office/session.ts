import { useCallback, useEffect, useRef, useState } from 'react'
import { initial, sameFormula, type Formula } from '../model'
import type { Artwork } from '../math/types'
import { connect, sameTarget, type OfficeHost, type Selection, type Target } from './host'
import type { RecordData } from './metadata'

interface Draft {
  source: Target | null
  formula: Formula
}

type Active = {
  selection: Selection | null
  formula: Formula
  issue: string
}
export const keyOf = (target?: Target | null) =>
  target ? JSON.stringify([target.slideId, target.shapeId]) : 'new'

export function errorMessage(error: unknown) {
  return error instanceof Error ? error.message : 'Something went wrong. Please try again.'
}

// Drafts live only in this task pane. A selection event can arrive while
// typing or after the user moves an equation. It must not reset the editor.
export class Drafts {
  readonly saved = new Map<string, Draft>()
  stash(active: Active) {
    const source = active.selection?.target ?? null
    const key = keyOf(source)
    if (source && sameFormula(active.formula, source.data.formula)) {
      this.saved.delete(key)
    } else {
      this.saved.set(key, { source, formula: active.formula })
    }
  }
  switchTo(active: Active, selection: Selection): Active {
    this.stash(active)
    const { target } = selection
    const saved = this.saved.get(keyOf(target))
    if (saved?.source && target && !sameTarget(saved.source, target)) {
      return {
        selection,
        formula: saved.formula,
        issue: 'This equation changed elsewhere. Copy your draft, then reload the selection.',
      }
    }
    return { selection, formula: saved?.formula ?? target?.data.formula ?? initial, issue: '' }
  }
}

export function useSession(office: boolean) {
  const [host, setHost] = useState<OfficeHost>()
  const [active, setActive] = useState<Active>({ selection: null, formula: initial, issue: '' })
  const [auto, setAuto] = useState(true)
  const [saving, setSaving] = useState(false)
  const drafts = useRef(new Drafts())
  const requestId = useRef(0)
  const writing = useRef(false)
  const current = useRef(active)
  current.current = active
  const change = (fields: Partial<Formula>) =>
    setActive((prev) => ({ ...prev, formula: { ...prev.formula, ...fields } }))
  const fail = useCallback(
    (e: unknown) => setActive((prev) => ({ ...prev, issue: errorMessage(e) })),
    [],
  )
  const refresh = useCallback(
    async (discard = false) => {
      if (!host || writing.current) return
      const n = ++requestId.current
      try {
        const selection = await host.read()
        if (n !== requestId.current) return
        const previous = current.current
        if (
          discard &&
          selection.target &&
          keyOf(previous.selection?.target) === keyOf(selection.target)
        ) {
          drafts.current.saved.delete(keyOf(selection.target))
          setActive({ selection, formula: selection.target.data.formula, issue: '' })
        } else {
          // While a conflict is unresolved, never rebase the draft automatically.
          if (
            previous.issue &&
            !discard &&
            previous.issue.startsWith('This equation changed elsewhere')
          )
            return
          setActive(drafts.current.switchTo(previous, selection))
        }
      } catch (error) {
        if (n === requestId.current) fail(error)
      }
    },
    [host, fail],
  )

  useEffect(() => {
    if (!office) return
    let live = true
    const timer = window.setTimeout(() => {
      if (live) fail(new Error('Could not connect to PowerPoint. Close and reopen this pane.'))
    }, 12000)
    void connect()
      .then(
        (instance) => {
          if (live) setHost(instance)
        },
        (error) => {
          if (live) fail(error)
        },
      )
      .finally(() => clearTimeout(timer))
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [office, fail])
  useEffect(() => {
    if (!host) return
    let timer: number
    const changed = () => {
      if (writing.current) return
      ++requestId.current
      clearTimeout(timer)
      timer = window.setTimeout(() => void refresh(), 60)
    }
    let off: (() => void) | undefined
    try {
      off = host.listen(changed, () => setAuto(false))
    } catch {
      setAuto(false)
    }
    void refresh()
    return () => {
      ++requestId.current
      clearTimeout(timer)
      off?.()
    }
  }, [host, refresh])

  const exclusive = async (work: () => Promise<void>) => {
    if (writing.current) return
    writing.current = true
    requestId.current++
    setSaving(true)
    try {
      await work()
    } catch (error) {
      fail(error)
      throw error
    } finally {
      writing.current = false
      setSaving(false)
    }
  }

  const reset = async () => {
    if (!office) {
      change({ tex: '' })
      return
    }
    if (!host) return
    await exclusive(async () => {
      if (active.selection?.target) drafts.current.stash(active)
      await host.clearSelection()
      drafts.current.saved.delete('new')
      setActive({
        selection: { ...active.selection!, target: null, multiple: false },
        formula: { ...active.formula, tex: '' },
        issue: '',
      })
    })
  }

  const write = async (art: Artwork, kind: RecordData['kind'], copy = false) => {
    if (!host || !active.selection || active.issue || active.selection.multiple)
      throw new Error('Select the slide again.')
    const { slideId, target } = active.selection
    await exclusive(async () => {
      const result = await host.write(active.formula, art, copy ? null : target, kind, slideId)
      drafts.current.saved.delete(keyOf(target))
      if (!target)
        drafts.current.saved.set('new', { source: null, formula: { ...active.formula, tex: '' } })
      setActive({
        selection: { slideId: result.slideId, target: result, multiple: false },
        formula: result.data.formula,
        issue: '',
      })
    })
  }
  return { ...active, host, auto, saving, refresh, change, reset, write }
}
