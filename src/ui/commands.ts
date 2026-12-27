import {
  snippet,
  snippetCompletion,
  type Completion,
  type CompletionContext,
} from '@codemirror/autocomplete'
import type { EditorView } from '@codemirror/view'

const t = String.raw
export const tools = [
  { name: 'Fraction', glyph: 'frac', label: '\\frac', pattern: t`\frac{#{1:a}}{#{2:b}}#{0}` },
  { name: 'Square root', glyph: 'sqrt', label: '\\sqrt', pattern: t`\sqrt{#{1:x}}#{0}` },
  { name: 'Superscript', glyph: 'x²', label: '^', pattern: '^{#{1:2}}#{0}' },
  { name: 'Subscript', glyph: 'xᵢ', label: '_', pattern: '_{#{1:i}}#{0}' },
  { name: 'Summation', glyph: '∑', label: '\\sum', pattern: t`\sum_{#{1:i=1}}^{#{2:n}} #{0}` },
  {
    name: 'Integral',
    glyph: '∫',
    label: '\\int',
    pattern: t`\int_{#{1:a}}^{#{2:b}} #{3:f(x)}\,d#{4:x}#{0}`,
  },
  {
    name: 'Matrix',
    glyph: 'matrix',
    label: '\\begin{pmatrix}',
    pattern: t`\begin{pmatrix}
  #{1:a} & #{2:b} \\
  #{3:c} & #{4:d}
\end{pmatrix}#{0}`,
  },
  { name: 'Limit', glyph: 'lim', label: '\\lim', pattern: t`\lim_{#{1:x} \to #{2:0}} #{0}` },
]
export const symbols = [
  {
    group: 'Greek letters',
    items: [
      ['α', 'alpha'],
      ['β', 'beta'],
      ['γ', 'gamma'],
      ['δ', 'delta'],
      ['ε', 'varepsilon'],
      ['ζ', 'zeta'],
      ['η', 'eta'],
      ['θ', 'theta'],
      ['λ', 'lambda'],
      ['μ', 'mu'],
      ['ν', 'nu'],
      ['ξ', 'xi'],
      ['π', 'pi'],
      ['ρ', 'rho'],
      ['σ', 'sigma'],
      ['τ', 'tau'],
      ['φ', 'phi'],
      ['ψ', 'psi'],
      ['ω', 'omega'],
      ['Γ', 'Gamma'],
      ['Δ', 'Delta'],
      ['Θ', 'Theta'],
      ['Λ', 'Lambda'],
      ['Ξ', 'Xi'],
      ['Π', 'Pi'],
      ['Σ', 'Sigma'],
      ['Φ', 'Phi'],
      ['Ψ', 'Psi'],
      ['Ω', 'Omega'],
    ],
  },
  {
    group: 'Operators, relations and sets',
    items: [
      ['±', 'pm'],
      ['×', 'times'],
      ['÷', 'div'],
      ['⋅', 'cdot'],
      ['≠', 'neq'],
      ['≈', 'approx'],
      ['≤', 'leq'],
      ['≥', 'geq'],
      ['∞', 'infty'],
      ['∂', 'partial'],
      ['∇', 'nabla'],
      ['∈', 'in'],
      ['∉', 'notin'],
      ['⊂', 'subset'],
      ['⊆', 'subseteq'],
      ['∅', 'emptyset'],
      ['∪', 'cup'],
      ['∩', 'cap'],
      ['∀', 'forall'],
      ['∃', 'exists'],
      ['∧', 'land'],
      ['∨', 'lor'],
      ['→', 'to'],
      ['←', 'leftarrow'],
      ['↔', 'leftrightarrow'],
      ['⇒', 'Rightarrow'],
      ['⇔', 'Leftrightarrow'],
      ['…', 'dots'],
      ['∝', 'propto'],
      ['∼', 'sim'],
    ],
  },
] as const

const more = [
  [
    '\\begin{aligned}',
    'Align',
    t`\begin{aligned}
  #{1:a} &= #{2:b} \\
  #{3:c} &= #{4:d}
\end{aligned}#{0}`,
  ],
  [
    '\\begin{cases}',
    'Piecewise function',
    t`\begin{cases}
  #{1:a} & #{2:x > 0} \\
  #{3:b} & #{4:x \leq 0}
\end{cases}#{0}`,
  ],
  ['\\begin{bmatrix}', 'Matrix', tools[6]!.pattern.replaceAll('pmatrix', 'bmatrix')],
  ['\\binom', 'Binomial coefficient', t`\binom{#{1:n}}{#{2:k}}#{0}`],
  ['\\dfrac', 'Fraction', t`\dfrac{#{1:a}}{#{2:b}}#{0}`],
  ['\\left', 'Parentheses', t`\left(#{1:x}\right)#{0}`],
  ['\\text', 'Text', t`\text{#{1}}#{0}`],
  ['\\ce', 'Chemistry', t`\ce{#{1:H2O}}#{0}`],
] as const

const options: Completion[] = [
  ...tools
    .filter((tool) => tool.label.startsWith('\\'))
    .map(({ label, pattern, name }) =>
      snippetCompletion(pattern, { label, detail: name, boost: 2 }),
    ),
  ...more.map(([label, detail, pattern]) => snippetCompletion(pattern, { label, detail })),
  ...symbols.flatMap((group) =>
    group.items.map(([detail, code]) => ({ label: '\\' + code, detail })),
  ),
  ...'sin cos tan cot sec csc arcsin arccos arctan log ln exp max min mod det right iint iiint oint prod bigcup bigcap cdots ldots ddots vdots hbar angle ell quad qquad le ge implies epsilon varphi chi kappa upsilon rightarrow mapsto equiv perp parallel ast oplus otimes circ'
    .split(' ')
    .map((code) => ({ label: '\\' + code })),
  ...'hat bar vec dot ddot mathbb mathrm mathcal mathbf mathsf operatorname boldsymbol overline underline tilde widehat widetilde cancel boxed'
    .split(' ')
    .map((code) => snippetCompletion('\\' + code + '{#{1:x}}#{0}', { label: '\\' + code })),
]
export function completions(context: CompletionContext) {
  const match = context.matchBefore(/\\[a-zA-Z]*(?:\{[a-z]*)?/)
  if (!match || (!context.explicit && match.text.length < 2)) return null
  return { from: match.from, options, validFor: /^\\[a-zA-Z]*(?:\{[a-z]*)?$/ }
}

export function insertTool(view: EditorView, tool: (typeof tools)[number]) {
  const { from, to } = view.state.selection.main
  const selected = view.state.sliceDoc(from, to)
  if (selected && ['frac', 'sqrt', 'x²', 'xᵢ'].includes(tool.glyph)) {
    // Selection text is inserted literally. It must not become snippet syntax.
    const before = tool.glyph === 'frac' ? '\\frac{' : tool.glyph === 'sqrt' ? '\\sqrt{' : '{'
    const after =
      tool.glyph === 'frac'
        ? '}{b}'
        : tool.glyph === 'sqrt'
          ? '}'
          : tool.glyph === 'x²'
            ? '}^{2}'
            : '}_{i}'
    const value = before + selected + after
    const end = from + value.length
    const selection = after === '}' ? { anchor: end } : { anchor: end - 2, head: end - 1 }
    view.dispatch({ changes: { from, to, insert: value }, selection, scrollIntoView: true })
  } else {
    snippet(tool.pattern)(view, null, from, to)
  }
  view.focus()
}

export function insertSymbol(view: EditorView, code: string) {
  const { from, to } = view.state.selection.main
  const insert = '\\' + code + ' '
  view.dispatch({
    changes: { from, to, insert },
    selection: { anchor: from + insert.length },
    scrollIntoView: true,
  })
  view.focus()
}
