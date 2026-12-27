import { useLayoutEffect, useRef, useState } from 'react'
import { EditorState, Prec, Transaction } from '@codemirror/state'
import { EditorView, keymap, lineNumbers, placeholder } from '@codemirror/view'
import {
  defaultKeymap,
  history,
  historyKeymap,
  undo,
  redo,
  undoDepth,
  redoDepth,
} from '@codemirror/commands'
import {
  acceptCompletion,
  autocompletion,
  closeBrackets,
  closeBracketsKeymap,
} from '@codemirror/autocomplete'
import {
  bracketMatching,
  HighlightStyle,
  StreamLanguage,
  syntaxHighlighting,
} from '@codemirror/language'
import { tags } from '@lezer/highlight'
import { Copy, CodeXml, Undo2, Redo2, ChevronDown } from 'lucide-react'
import { completions, insertSymbol, insertTool, symbols, tools } from './commands'
import { IconButton, Dialog } from './Controls'

const texLanguage = StreamLanguage.define({
  token(stream) {
    if (stream.match(/^\\(?:[A-Za-z]+|.)/)) return 'keyword'
    if (stream.match(/^%.*/)) return 'comment'
    if (stream.match(/^\d+(?:\.\d+)?/)) return 'number'
    if (stream.match(/^[{}[\]()]/)) return 'bracket'
    if (stream.match(/^[+\-^_=<>*/&]/)) return 'operator'
    stream.next()
    return null
  },
  languageData: { closeBrackets: { brackets: ['(', '[', '{'] } },
})

const highlight = HighlightStyle.define([
  { tag: tags.keyword, color: 'var(--command)', fontWeight: '550' },
  { tag: tags.comment, color: 'var(--muted)', fontStyle: 'italic' },
  { tag: tags.number, color: 'var(--number)' },
  { tag: tags.bracket, color: 'var(--bracket)' },
  { tag: tags.operator, color: 'var(--operator)' },
])

interface Props {
  value: string
  onChange: (value: string) => void
  copy: () => void
  submit: () => void
  disabled: boolean
}

function glyph(name: string) {
  if (name === 'frac')
    return (
      <span className="fraction">
        <i>a</i>
        <i>b</i>
      </span>
    )
  if (name === 'sqrt')
    return (
      <span className="radical">
        √<i>x</i>
      </span>
    )
  if (name === 'matrix')
    return (
      <span className="matrix">
        <i />
        <i />
        <i />
        <i />
      </span>
    )
  if (name === 'x²')
    return (
      <span className="power">
        <i>x</i>
        <sup>2</sup>
      </span>
    )
  if (name === 'xᵢ')
    return (
      <span className="power">
        <i>x</i>
        <sub>i</sub>
      </span>
    )
  return <span className={name === 'lim' ? 'limit' : 'symbol'}>{name}</span>
}

export function Editor(props: Props) {
  const callbacks = useRef(props)
  const view = useRef<EditorView | null>(null)
  const mount = useRef<HTMLDivElement>(null)
  const [canUndo, setCanUndo] = useState(false)
  const [canRedo, setCanRedo] = useState(false)
  const [symbolDialog, setSymbolDialog] = useState(false)
  useLayoutEffect(() => {
    callbacks.current = props
  })
  useLayoutEffect(() => {
    const cm = new EditorView({
      parent: mount.current!,
      state: EditorState.create({
        doc: callbacks.current.value,
        extensions: [
          texLanguage,
          syntaxHighlighting(highlight),
          history(),
          lineNumbers(),
          EditorView.lineWrapping,
          bracketMatching(),
          closeBrackets(),
          placeholder('Type LaTeX here…'),
          EditorView.contentAttributes.of({
            'aria-label': 'LaTeX input',
            'aria-multiline': 'true',
            autocorrect: 'off',
            autocapitalize: 'off',
            spellcheck: 'false',
          }),
          autocompletion({
            override: [completions],
            icons: false,
            activateOnTypingDelay: 45,
            interactionDelay: 0,
            maxRenderedOptions: 8,
          }),
          Prec.highest(
            keymap.of([
              {
                key: 'Mod-Enter',
                run: (v) => {
                  if (v.composing) return false
                  callbacks.current.submit()
                  return true
                },
              },
              { key: 'Tab', run: acceptCompletion },
            ]),
          ),
          keymap.of([...closeBracketsKeymap, ...historyKeymap, ...defaultKeymap]),
          EditorView.updateListener.of((update) => {
            if (update.docChanged) {
              setCanUndo(undoDepth(update.state) > 0)
              setCanRedo(redoDepth(update.state) > 0)
              const next = update.state.doc.toString()
              if (next !== callbacks.current.value) callbacks.current.onChange(next)
            }
          }),
        ],
      }),
    })
    view.current = cm
    return () => {
      cm.destroy()
      view.current = null
    }
  }, [])
  useLayoutEffect(() => {
    const cm = view.current
    if (cm && props.value !== cm.state.doc.toString()) {
      cm.dispatch({
        changes: { from: 0, to: cm.state.doc.length, insert: props.value },
        selection: { anchor: props.value.length },
        annotations: Transaction.userEvent.of('input.replace'),
      })
    }
  }, [props.value])

  return (
    <section className="editor panel" aria-label="Equation input">
      <div className="panel-header">
        <h2>
          <CodeXml />
          LaTeX
        </h2>
        <div className="actions">
          <IconButton
            disabled={!canUndo || props.disabled}
            label="Undo"
            onClick={() => {
              undo(view.current!)
              view.current?.focus()
            }}
          >
            <Undo2 />
          </IconButton>
          <IconButton
            disabled={!canRedo || props.disabled}
            label="Redo"
            onClick={() => {
              redo(view.current!)
              view.current?.focus()
            }}
          >
            <Redo2 />
          </IconButton>
          <span className="divider" />
          <IconButton label="Copy LaTeX" disabled={!props.value} onClick={props.copy}>
            <Copy />
          </IconButton>
        </div>
      </div>
      <div className="math-tools" role="group" aria-label="Math shortcuts">
        {tools.map((tool) => (
          <button
            key={tool.name}
            type="button"
            disabled={props.disabled}
            aria-label={tool.name}
            title={tool.name + '  ' + tool.label}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => insertTool(view.current!, tool)}
          >
            {glyph(tool.glyph)}
          </button>
        ))}
        <span className="divider" />
        <button
          className="more-symbols"
          type="button"
          aria-label="Insert symbol"
          title="Greek letters and symbols"
          disabled={props.disabled}
          onClick={() => setSymbolDialog(true)}
        >
          <span>Ω</span>
          <ChevronDown />
        </button>
      </div>
      <div className="cm-mount" inert={props.disabled} ref={mount} />
      {symbolDialog && (
        <Dialog title="Insert symbol" close={() => setSymbolDialog(false)}>
          {symbols.map(({ group, items }) => (
            <section className="symbols" key={group}>
              <h3>{group}</h3>
              <div>
                {items.map(([label, code]) => (
                  <button
                    type="button"
                    key={code}
                    title={'\\' + code}
                    onClick={() => {
                      setSymbolDialog(false)
                      insertSymbol(view.current!, code)
                    }}
                  >
                    {label}
                  </button>
                ))}
              </div>
            </section>
          ))}
        </Dialog>
      )}
    </section>
  )
}
