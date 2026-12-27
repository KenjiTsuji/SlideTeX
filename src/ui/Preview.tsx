import { useState, useEffect, useMemo } from 'react'
import {
  CircleAlert,
  Eye,
  Maximize2,
  Minus,
  Moon,
  Plus,
  Sun,
  Check,
  ChevronDown,
} from 'lucide-react'
import { clamp, palette, MAX_FONT, MIN_FONT, validFormula, lightInk, type Formula } from '../model'
import { makeArtwork, svgUrl } from '../math/artwork'
import { cached, render, renderKey } from '../math/client'
import type { Artwork, RenderResult } from '../math/types'
import { Dialog, IconButton } from './Controls'

export function usePreview(formula: Formula, target: string) {
  const { tex, display } = formula
  const key = renderKey(tex, display)
  const [response, setResponse] = useState<{ key: string; result: RenderResult }>()
  const [previous, setPrevious] = useState<{ target: string; art: Artwork }>()
  const [invalid, setInvalid] = useState<RenderResult>()
  const result = cached(tex, display) || (response?.key === key ? response.result : undefined)

  useEffect(() => {
    if (!tex.trim() || cached(tex, display)) return
    let active = true
    const timer = setTimeout(() => {
      void render(tex, display, true).then((result) => {
        if (active) setResponse({ key, result })
      })
    }, 55)
    return () => {
      active = false
      clearTimeout(timer)
    }
  }, [tex, display, key])

  const art = useMemo(
    () =>
      result && 'image' in result && validFormula(formula)
        ? makeArtwork(result.image, formula)
        : undefined,
    [result, formula],
  )
  useEffect(() => {
    if (art) setPrevious({ target, art })
  }, [art, target])
  // Do not flash errors for incomplete commands between keystrokes.
  // Actions are still disabled as soon as the editor content changes.
  useEffect(() => {
    if (!result || !('error' in result)) return
    const timer = setTimeout(() => setInvalid(result), 360)
    return () => clearTimeout(timer)
  }, [result])
  const error = result && result === invalid && 'error' in result ? result.error : undefined
  return {
    art,
    visible: tex.trim()
      ? (art ?? (previous?.target === target ? previous.art : undefined))
      : undefined,
    error,
    pending: !!tex.trim() && !result,
  }
}

export function Preview({
  formula,
  preview,
}: {
  formula: Formula
  preview: ReturnType<typeof usePreview>
}) {
  const [contrast, setContrast] = useState<boolean>()
  const [expand, setExpand] = useState(false)
  const [zoom, setZoom] = useState(1)
  const dark = contrast ?? lightInk(formula.color)
  const { visible, error, pending } = preview
  const url = useMemo(() => (visible ? svgUrl(visible.svg) : ''), [visible])
  useEffect(() => setContrast(undefined), [formula.color])
  const content = (large: boolean) => (
    <div
      className={
        'stage' +
        (dark ? ' stage-dark' : '') +
        (error ? ' invalid' : '') +
        (!large && zoom > 1 && !error ? ' zoomed' : '')
      }
    >
      {visible ? (
        <img
          src={url}
          alt="Equation preview"
          style={{ width: large ? '86%' : ((visible.width * 4) / 3) * zoom + 'px' }}
        />
      ) : (
        <span className="empty-preview">
          {pending ? 'Rendering…' : error ? '' : 'Your equation will appear here'}
        </span>
      )}
      {error && (
        <div className="render-error" role="alert">
          <CircleAlert />
          {error}
        </div>
      )}
    </div>
  )
  return (
    <section className="preview panel" aria-label="Preview">
      <div className="panel-header">
        <h2>
          <Eye />
          Preview
        </h2>
        <div className="actions">
          <div className="zoomer">
            <IconButton
              label="Zoom out"
              disabled={zoom <= 0.5}
              onClick={() => setZoom((v) => v - 0.25)}
            >
              <Minus />
            </IconButton>
            <button type="button" aria-label="Reset zoom" onClick={() => setZoom(1)}>
              {Math.round(zoom * 100)}%
            </button>
            <IconButton
              label="Zoom in"
              disabled={zoom >= 2}
              onClick={() => setZoom((v) => v + 0.25)}
            >
              <Plus />
            </IconButton>
          </div>
          <span className="divider" />
          <IconButton
            label={dark ? 'Use light background' : 'Use dark background'}
            aria-pressed={dark}
            onClick={() => setContrast(!dark)}
          >
            {dark ? <Sun /> : <Moon />}
          </IconButton>
          <IconButton label="Expand preview" onClick={() => setExpand(true)} disabled={!visible}>
            <Maximize2 />
          </IconButton>
        </div>
      </div>
      {content(false)}
      {expand && (
        <Dialog wide title="Preview" close={() => setExpand(false)}>
          {content(true)}
        </Dialog>
      )}
    </section>
  )
}

const names = ['Black', 'Blue', 'Green', 'Red', 'White']
function FontSize({ value, change }: { value: number; change: (next: number) => void }) {
  const [input, setInput] = useState(String(value))
  useEffect(() => setInput(String(value)), [value])
  const commit = () => {
    const size = clamp(Math.round(+input || value), MIN_FONT, MAX_FONT)
    setInput(String(size))
    change(size)
  }
  return (
    <div className="font-stepper" title="Font size">
      <IconButton
        label="Decrease font size"
        disabled={value <= MIN_FONT}
        onClick={() => change(Math.max(MIN_FONT, value - 2))}
      >
        <Minus />
      </IconButton>
      <label>
        <input
          aria-label="Font size"
          inputMode="numeric"
          value={input}
          maxLength={3}
          onFocus={(e) => e.target.select()}
          onBlur={commit}
          onKeyDown={(e) => {
            if (e.key === 'Enter') e.currentTarget.blur()
            if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
              e.preventDefault()
              change(clamp(value + (e.key === 'ArrowUp' ? 1 : -1), MIN_FONT, MAX_FONT))
            }
          }}
          onChange={(e) => {
            const text = e.target.value
            if (!/^\d*$/.test(text)) return
            setInput(text)
            if (+text >= MIN_FONT && +text <= MAX_FONT) change(+text)
          }}
        />
        <span>pt</span>
      </label>
      <IconButton
        label="Increase font size"
        disabled={value >= MAX_FONT}
        onClick={() => change(Math.min(MAX_FONT, value + 2))}
      >
        <Plus />
      </IconButton>
    </div>
  )
}

export function Formatting({
  value,
  change,
}: {
  value: Formula
  change: (field: Partial<Formula>) => void
}) {
  return (
    <div className="formatting">
      <div className="display-select">
        <select
          aria-label="Math style"
          value={value.display ? 'block' : 'inline'}
          onChange={(e) => change({ display: e.target.value === 'block' })}
        >
          <option value="block">Display</option>
          <option value="inline">Inline</option>
        </select>
        <ChevronDown />
      </div>
      <FontSize value={value.size} change={(size) => change({ size })} />
      <span className="divider" />
      <div className="colors" role="group" aria-label="Equation color">
        {palette.map((color, index) => (
          <button
            aria-label={names[index]}
            title={names[index]}
            type="button"
            key={color}
            className="swatch"
            style={{ background: color }}
            aria-pressed={value.color === color}
            onClick={() => change({ color })}
          >
            {value.color === color && (
              <Check style={{ color: lightInk(color) ? '#141623' : 'white' }} />
            )}
          </button>
        ))}
        <label
          className={'custom-color' + (palette.includes(value.color) ? '' : ' picked')}
          title="Custom color"
          style={palette.includes(value.color) ? undefined : { background: value.color }}
        >
          <input
            type="color"
            aria-label="Custom color"
            value={value.color}
            onChange={(e) => change({ color: e.target.value.toUpperCase() })}
          />
        </label>
      </div>
    </div>
  )
}
