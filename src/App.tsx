import { useRef, useState, useEffect, type ChangeEvent } from 'react'
import {
  ArrowUpRight,
  Bookmark,
  Check,
  ChevronDown,
  CircleHelp,
  ClipboardCopy,
  Copy,
  Download,
  FileImage,
  FileUp,
  FolderOpen,
  ImageDown,
  LayoutGrid,
  Plus,
  Presentation,
  RefreshCw,
  X,
  FileCode2,
  ImagePlus,
  CircleAlert,
  LoaderCircle,
} from 'lucide-react'
import { type Formula, sameFormula } from './model'
import { copyImage, save, type Format } from './export'
import { formulasFromSlides } from './office/presentation'
import { fileLimit, sizeError } from './office/parts'
import { errorMessage, keyOf, useSession } from './office/session'
import { Dialog, IconButton, Logo, useDismiss } from './ui/Controls'
import { DeckBar, DeckPicker } from './ui/Deck'
import { useDeck } from './ui/useDeck'
import { Editor } from './ui/Editor'
import { Help } from './ui/Help'
import { Formatting, Preview, usePreview } from './ui/Preview'
import { Library, MiniFormula, useLibrary, type ListType } from './ui/Library'

const office = !!document.querySelector('meta[name="slidetex-host"]')
const shortcut = /Mac|iPhone|iPad/.test(navigator.platform) ? '⌘ + Enter' : 'Ctrl + Enter'

export default function App() {
  const session = useSession(office)
  const { formula, selection, issue, host, change } = session
  const { target } = selection ?? {}
  const presentation = useDeck(formula, choose)
  const context = presentation.context ?? keyOf(target)
  const preview = usePreview(formula, context)
  const library = useLibrary()
  const [tab, setTab] = useState<ListType>('templates')
  const [dialog, setDialog] = useState<'help' | 'install' | 'library' | 'import' | null>(null)
  const [imported, setImported] = useState<Formula[]>([])
  const file = useRef<HTMLInputElement>(null)
  const [menu, setMenu] = useState(false)
  const [result, setResult] = useState<{ text: string; error: boolean }>()
  const [busy, setBusy] = useState(false)
  const inProgress = useRef(false)
  const menuRef = useDismiss(menu, () => setMenu(false))
  const editor = useRef<HTMLElement>(null)
  const kind = target?.data.kind ?? (host?.caps.fill ? 'fill' : 'svg')
  const enabled = !!preview.art && !busy && !session.saving
  const canSubmit = enabled && (!office || (!!host && !!selection && !issue && !selection.multiple))
  const saved = library.items.favorites.some((f) => sameFormula(f, formula))

  function message(text: string, error = false) {
    setResult({ text, error })
  }
  useEffect(() => {
    if (!result) return
    const timer = window.setTimeout(() => setResult(undefined), result.error ? 7000 : 2600)
    return () => clearTimeout(timer)
  }, [result])

  function focusEditor() {
    requestAnimationFrame(() => {
      const area = editor.current?.querySelector<HTMLElement>('.cm-content')
      area?.focus({ preventScroll: true })
      if ((editor.current?.getBoundingClientRect().top ?? 0) < -20)
        editor.current?.scrollIntoView({ block: 'start' })
    })
  }
  function choose(value: Formula, keepStyle = false) {
    change(keepStyle ? { tex: value.tex } : value)
    setDialog(null)
    focusEditor()
  }
  function openFile() {
    setMenu(false)
    setDialog(null)
    file.current?.click()
  }
  async function readFile(e: ChangeEvent<HTMLInputElement>) {
    const item = e.target.files?.[0]
    if (!item || inProgress.current) return
    e.target.value = ''
    setBusy(true)
    inProgress.current = true
    try {
      if (item.size > fileLimit) throw new Error(sizeError)
      const bytes = new Uint8Array(await item.arrayBuffer())
      if (!office) {
        if (presentation.open(bytes, item.name)) message('Equation loaded from PowerPoint')
        return
      }
      const equations = formulasFromSlides(bytes)
      if (equations.length === 1) {
        choose(equations[0]!)
        message('Equation loaded from PowerPoint')
      } else {
        setImported(equations)
        setDialog('import')
      }
    } catch (e) {
      message(errorMessage(e), true)
    } finally {
      inProgress.current = false
      setBusy(false)
    }
  }
  async function copySource() {
    try {
      await navigator.clipboard.writeText(formula.tex)
      message('LaTeX copied')
    } catch {
      message('Clipboard unavailable. Select and copy the LaTeX in the editor.', true)
    }
  }

  type Action = Format | 'image' | 'apply' | 'asSvg' | 'duplicate' | 'copyDeck'
  async function run(action: Action) {
    const art = preview.art
    if (!enabled || !art || inProgress.current) return
    setMenu(false)
    setBusy(true)
    inProgress.current = true
    try {
      if (action === 'apply' || action === 'asSvg' || action === 'duplicate') {
        const duplicate = action !== 'apply'
        await session.write(
          art,
          action === 'asSvg' ? 'svg' : duplicate && host?.caps.fill ? 'fill' : kind,
          duplicate,
        )
        message(target && !duplicate ? 'Equation updated' : 'Equation inserted')
      } else if (action === 'copyDeck') {
        message(await presentation.save(art))
      } else if (action === 'image') {
        const ok = await copyImage(art)
        message(ok ? 'Image copied' : 'Clipboard unavailable. Saved a PNG instead.')
      } else {
        await save(action, formula, art)
        message(action === 'pptx' ? 'PowerPoint slide saved' : action.toUpperCase() + ' saved')
      }
      library.remember(formula)
    } catch (error) {
      message(errorMessage(error), true)
    } finally {
      inProgress.current = false
      setBusy(false)
    }
  }
  // Cmd/Ctrl+Enter often arrives before the 55 ms debounce has elapsed.
  // Queue that exact edit and drop it if the source or selection changes.
  const queued = useRef<{ formula: Formula; key: string } | null>(null)
  const mainAction = office ? 'apply' : presentation.file ? 'copyDeck' : 'pptx'
  const submit = () => {
    if (canSubmit) void run(mainAction)
    else if (preview.pending && !busy && !issue && !selection?.multiple) {
      queued.current = { formula, key: context }
    }
  }
  useEffect(() => {
    const requested = queued.current
    if (!requested) return
    if (
      requested.formula !== formula ||
      requested.key !== context ||
      issue ||
      selection?.multiple
    ) {
      queued.current = null
    } else if (!preview.pending) {
      queued.current = null
      if (canSubmit) void run(mainAction)
    }
  })
  const submitText = office
    ? target
      ? 'Update equation'
      : 'Insert equation'
    : presentation.file
      ? 'Save a copy'
      : 'Save as PowerPoint'
  const reset = async () => {
    try {
      presentation.add()
      await session.reset()
      focusEditor()
    } catch (error) {
      message(errorMessage(error), true)
    }
  }
  const libProps = { tab, setTab, pick: choose, library, openFile }
  return (
    <div className={office ? 'app office' : 'app standalone'}>
      <header className="app-bar">
        <div className="wrap header-row">
          <Logo />
          <div className="header-tools">
            {!office && (
              <button
                className="button install-button"
                type="button"
                onClick={() => setDialog('install')}
              >
                <Presentation />
                Use in PowerPoint
                <ArrowUpRight />
              </button>
            )}
            {office && (
              <>
                <IconButton label="Templates and history" onClick={() => setDialog('library')}>
                  <LayoutGrid />
                </IconButton>
                <IconButton
                  label="Reload selection"
                  disabled={!host || busy}
                  onClick={() => void session.refresh(!!session.conflict)}
                >
                  <RefreshCw />
                </IconButton>
              </>
            )}
            <span className="divider" />
            <IconButton label="Help" onClick={() => setDialog('help')}>
              <CircleHelp />
            </IconButton>
          </div>
        </div>
      </header>
      <main className="wrap">
        <div className="heading">
          {office ? (
            <div className="mode">
              <span className={'status-dot' + (issue ? ' warning' : '')} />
              {issue
                ? session.conflict
                  ? 'Review changes'
                  : host
                    ? 'Check selection'
                    : 'Check connection'
                : !host
                  ? 'Connecting…'
                  : target
                    ? 'Editing equation'
                    : 'New equation'}
            </div>
          ) : (
            <h1>Equation editor</h1>
          )}
          <div className="heading-actions">
            {!office && (
              <button
                className="button subtle"
                type="button"
                onClick={openFile}
                disabled={busy}
                title="Open a PowerPoint presentation"
              >
                <FolderOpen />
                Open
              </button>
            )}
            <button
              type="button"
              className="button subtle"
              onClick={() => void reset()}
              disabled={busy || session.saving || (office && (!host || !selection))}
            >
              <Plus />
              New
            </button>
          </div>
        </div>

        <input
          ref={file}
          hidden
          type="file"
          accept=".pptx"
          onChange={readFile}
          aria-label="Open PowerPoint file"
        />
        {presentation.file && (
          <div inert={busy}>
            <DeckBar
              file={presentation.file}
              change={presentation.change}
              detach={() => {
                presentation.detach()
                focusEditor()
              }}
            />
          </div>
        )}
        {office && (
          <div className="office-messages" role="status">
            {issue ? (
              <p className="warning-message">{issue}</p>
            ) : selection?.multiple ? (
              <p>Select one equation to edit.</p>
            ) : !session.auto ? (
              <p>Select an equation and click Reload selection.</p>
            ) : null}
          </div>
        )}

        <section className="workspace" ref={editor}>
          <div className="panels">
            <Editor
              key={context}
              value={formula.tex}
              disabled={session.saving}
              onChange={(tex) => change({ tex })}
              copy={() => void copySource()}
              submit={submit}
            />
            <Preview key={'preview-' + context} formula={formula} preview={preview} />
          </div>

          <div className="workspace-bottom">
            <div className="style-row" inert={session.saving}>
              <Formatting value={formula} change={change} />
              <IconButton
                label={saved ? 'Remove from favorites' : 'Add to favorites'}
                disabled={!preview.art}
                aria-pressed={saved}
                onClick={() => {
                  library.toggle(formula)
                  message(saved ? 'Removed from favorites' : 'Added to favorites')
                }}
                className={'bookmark-current' + (saved ? ' marked' : '')}
              >
                <Bookmark fill={saved ? 'currentColor' : 'none'} />
              </IconButton>
            </div>
            <div className="output">
              {!office && (
                <button
                  className="button secondary copy-image"
                  type="button"
                  disabled={!enabled}
                  onClick={() => void run('image')}
                  title="Copy as a transparent PNG"
                >
                  <Copy />
                  Copy image
                </button>
              )}
              <div className="split" ref={menuRef}>
                <button
                  type="button"
                  className="button primary submit"
                  disabled={!canSubmit}
                  title={submitText + '  ' + shortcut}
                  onClick={submit}
                >
                  {busy ? (
                    <LoaderCircle className="spinner" />
                  ) : office ? (
                    target ? (
                      <Check />
                    ) : (
                      <Plus />
                    )
                  ) : (
                    <Download />
                  )}
                  {submitText}
                  {office && <kbd>{shortcut}</kbd>}
                </button>
                <button
                  type="button"
                  className="button primary open-menu"
                  disabled={!enabled}
                  aria-label="More export options"
                  aria-expanded={menu}
                  onClick={() => setMenu(!menu)}
                >
                  <ChevronDown />
                </button>
                {menu && (
                  <div className="menu">
                    {office && target && host?.caps.fill && (
                      <button
                        type="button"
                        disabled={!canSubmit}
                        onClick={() => void run('duplicate')}
                      >
                        <ImagePlus />
                        Insert as a new equation
                      </button>
                    )}
                    {office && host?.caps.svg && kind !== 'svg' && (
                      <button type="button" disabled={!canSubmit} onClick={() => void run('asSvg')}>
                        <FileUp />
                        Insert as a new SVG
                      </button>
                    )}
                    {office && (
                      <button type="button" onClick={() => void run('image')}>
                        <ClipboardCopy />
                        Copy image
                      </button>
                    )}
                    <button type="button" onClick={() => void run('svg')}>
                      <FileCode2 />
                      Save as SVG
                    </button>
                    <button type="button" onClick={() => void run('png')}>
                      <FileImage />
                      Save as PNG
                    </button>
                    {(office || presentation.file) && (
                      <button type="button" onClick={() => void run('pptx')}>
                        <ImageDown />
                        {presentation.file ? 'Save equation only' : 'Save as PowerPoint'}
                      </button>
                    )}
                    {office && (
                      <button type="button" onClick={openFile}>
                        <FolderOpen />
                        Import from PPTX
                      </button>
                    )}
                  </div>
                )}
              </div>
            </div>
          </div>
        </section>

        {office ? (
          <div className="pane-footer">
            {kind === 'svg' && host && (
              <p>Updating an SVG replaces the picture and removes its animations.</p>
            )}
            <button type="button" className="text-button" onClick={() => setDialog('library')}>
              <LayoutGrid />
              Templates & history
            </button>
          </div>
        ) : (
          <Library {...libProps} />
        )}
      </main>
      {presentation.picker && <DeckPicker {...presentation.picker} />}
      {dialog === 'library' && (
        <Dialog wide title="Equation library" close={() => setDialog(null)}>
          <Library {...libProps} compact />
        </Dialog>
      )}
      {dialog === 'import' && (
        <Dialog title="Choose an equation" close={() => setDialog(null)}>
          <div className="imported">
            {imported.map((item, i) => (
              <button type="button" aria-label={item.tex} onClick={() => choose(item)} key={i}>
                <MiniFormula formula={item} />
              </button>
            ))}
          </div>
        </Dialog>
      )}
      {(dialog === 'help' || dialog === 'install') && (
        <Help
          install={dialog === 'install'}
          office={office}
          shortcut={shortcut}
          close={() => setDialog(null)}
        />
      )}
      {result && (
        <div
          className={'toast' + (result.error ? ' toast-error' : '')}
          role={result.error ? 'alert' : 'status'}
        >
          {result.error ? <CircleAlert /> : <Check />}
          <span>{result.text}</span>
          <IconButton label="Dismiss notification" onClick={() => setResult(undefined)}>
            <X />
          </IconButton>
        </div>
      )}
    </div>
  )
}
