import { mathjax } from '@mathjax/src/js/mathjax.js'
import { TeX } from '@mathjax/src/js/input/tex.js'
import { SVG } from '@mathjax/src/js/output/svg.js'
import { MathJaxTexFont } from '@mathjax/mathjax-tex-font/js/svg.js'
import { liteAdaptor } from '@mathjax/src/js/adaptors/liteAdaptor.js'
import type { LiteElement, LiteNode } from '@mathjax/src/js/adaptors/lite/Element.js'
import type { LiteDocument } from '@mathjax/src/js/adaptors/lite/Document.js'
import type { LiteText } from '@mathjax/src/js/adaptors/lite/Text.js'
import { RegisterHTMLHandler } from '@mathjax/src/js/handlers/html.js'
import '@mathjax/src/js/input/tex/ams/AmsConfiguration.js'
import '@mathjax/src/js/input/tex/newcommand/NewcommandConfiguration.js'
import '@mathjax/src/js/input/tex/mathtools/MathtoolsConfiguration.js'
import '@mathjax/src/js/input/tex/boldsymbol/BoldsymbolConfiguration.js'
import '@mathjax/src/js/input/tex/cancel/CancelConfiguration.js'
import '@mathjax/src/js/input/tex/color/ColorConfiguration.js'
import '@mathjax/src/js/input/tex/braket/BraketConfiguration.js'
import '@mathjax/src/js/input/tex/mhchem/MhchemConfiguration.js'
import '@mathjax/src/js/input/tex/textmacros/TextMacrosConfiguration.js'
import { mathBody, MAX_LENGTH } from '../model'
import type { Typeset } from './types'

const adaptor = liteAdaptor()
RegisterHTMLHandler(adaptor)
const output = new SVG<LiteElement, LiteText, LiteDocument>({
  fontData: MathJaxTexFont,
  fontCache: 'none',
  displayOverflow: 'overflow',
})
const packages = [
  'base',
  'ams',
  'newcommand',
  'mathtools',
  'boldsymbol',
  'cancel',
  'color',
  'braket',
  'mhchem',
  'textmacros',
]

// Only emit geometry and text. No incoming SVG, links, style declarations,
// external paint servers or MathJax's source/debug attributes reach Office.
const elements = new Set([
  'g',
  'path',
  'rect',
  'line',
  'circle',
  'ellipse',
  'polygon',
  'polyline',
  'text',
  'tspan',
  'svg',
])
const attributes = new Set([
  'd',
  'x',
  'y',
  'x1',
  'x2',
  'y1',
  'y2',
  'cx',
  'cy',
  'r',
  'rx',
  'ry',
  'points',
  'width',
  'height',
  'fill',
  'stroke',
  'stroke-width',
  'stroke-linecap',
  'stroke-linejoin',
  'stroke-dasharray',
  'fill-rule',
  'transform',
  'viewBox',
  'preserveAspectRatio',
  'font-size',
  'font-style',
  'font-weight',
  'font-family',
  'text-anchor',
  'opacity',
])
function clean(node: LiteNode) {
  if (!('attributes' in node)) return
  if (!elements.has(node.kind)) throw new Error('This equation cannot be converted to an image.')
  for (const { name, value } of adaptor.allAttributes(node)) {
    if (!attributes.has(name)) adaptor.removeAttribute(node, name)
    else if (
      (name === 'fill' || name === 'stroke') &&
      !/^(?:#[0-9a-f]{3,8}|[a-z]+|rgba?\([\d.,% ]+\))$/i.test(value)
    ) {
      throw new Error('Use a color name or hex value.')
    }
  }
  for (const child of node.children) clean(child)
}

function message(detail: string) {
  const unsupported = detail.match(/Undefined control sequence (.+)/)
  if (unsupported) return `${unsupported[1]} is not supported.`
  if (/Missing close brace|Extra open brace/.test(detail)) return 'Add a closing brace }.'
  if (/Extra close brace/.test(detail)) return 'Remove the extra closing brace }.'
  if (/Missing argument/.test(detail)) return 'This command needs an argument.'
  if (/Missing .*right/.test(detail)) return 'Add a matching \\right delimiter.'
  if (/Double superscript/.test(detail)) return 'Group the superscript with braces { }.'
  if (/Double subscript/.test(detail)) return 'Group the subscript with braces { }.'
  if (/maximum|buffer|recursive|Too many/i.test(detail))
    return 'Simplify the equation or shorten its macros.'
  return detail
}

export function typeset(tex: string, display = true): Typeset {
  if (tex.length > MAX_LENGTH)
    throw new Error(`Equations can be up to ${MAX_LENGTH} characters long.`)
  const math = mathBody(tex)
  if (!math) throw new Error('Enter an equation.')
  // The input object owns user macros and alignment counters. Isolate it
  // per equation so definitions can't leak to another slide.
  const input = new TeX<LiteElement, LiteText, LiteDocument>({
    packages,
    maxMacros: 1000,
    maxBuffer: 16 * 1024,
    formatError: (_: unknown, error: { message: string }) => {
      throw new Error(message(error.message))
    },
  })
  const doc = mathjax.document('', { InputJax: input, OutputJax: output })
  const wrapper = doc.convert(math, {
    display,
    em: 16,
    ex: 7.072,
    containerWidth: 1200,
  }) as LiteElement
  const svg = adaptor.tags(wrapper, 'svg')[0]
  if (!svg) throw new Error('Could not render the equation.')
  const [x, y, width, height] = String(adaptor.getAttribute(svg, 'viewBox'))
    .split(/\s+/)
    .map(Number)
  if (
    x == null ||
    y == null ||
    !width ||
    !height ||
    !Number.isFinite(x + y + width + height) ||
    width <= 0 ||
    height <= 0 ||
    width > 150000 ||
    height > 75000
  ) {
    throw new Error(
      'Check the equation dimensions. Try splitting a long equation over several lines.',
    )
  }
  clean(svg)
  const body = adaptor.innerHTML(svg)
  if (body.length > 2_000_000) throw new Error('Split this expression into smaller equations.')
  // Keep radical overbars, italic overshoots and stroke edges inside the image.
  const pad = 75
  return {
    body,
    viewBox: [x - pad, y - pad, width + 2 * pad, height + 2 * pad].join(' '),
    width: (width + 2 * pad) / 1000,
    height: (height + 2 * pad) / 1000,
  }
}
