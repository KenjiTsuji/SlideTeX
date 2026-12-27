export const MAX_LENGTH = 4096
export const MIN_FONT = 8
export const MAX_FONT = 120

export interface Formula {
  tex: string
  size: number
  color: string
  display: boolean
}

export interface Dimensions {
  width: number
  height: number
}
export interface Frame extends Dimensions {
  left: number
  top: number
}

export const palette = ['#171B2A', '#4556D7', '#007F74', '#D83A43', '#FFFFFF']
export const initial: Formula = {
  tex: String.raw`\int_{-\infty}^{\infty}
  e^{-x^2}\,dx = \sqrt{\pi}`,
  size: 32,
  color: palette[0]!,
  display: true,
}

export function validFormula(f: unknown): f is Formula {
  if (!f || typeof f !== 'object') return false
  const { tex, color, size, display } = f as Partial<Formula>
  return (
    typeof tex === 'string' &&
    !!tex.trim() &&
    tex.length <= MAX_LENGTH &&
    typeof color === 'string' &&
    /^#[0-9a-f]{6}$/i.test(color) &&
    typeof size === 'number' &&
    Number.isFinite(size) &&
    size >= MIN_FONT &&
    size <= MAX_FONT &&
    typeof display === 'boolean'
  )
}

export function sameFormula(a: Formula, b: Formula): boolean {
  return a.tex === b.tex && a.color === b.color && a.size === b.size && a.display === b.display
}

export function lightInk(color: string) {
  const rgb = Number.parseInt(color.slice(1), 16)
  return (rgb >> 16) * 299 + ((rgb >> 8) & 255) * 587 + (rgb & 255) * 114 > 180000
}

// Accept a single piece of math pasted from a document, retaining the original
// text (including delimiters and whitespace) in the shape tag and editor.
export function mathBody(source: string) {
  const trimmed = source.trim()
  const pairs = [
    ['$$', '$$'],
    ['\\[', '\\]'],
    ['\\(', '\\)'],
    ['$', '$'],
  ] as const
  for (const [left, right] of pairs) {
    if (
      trimmed.startsWith(left) &&
      trimmed.endsWith(right) &&
      trimmed.length >= left.length + right.length
    ) {
      return trimmed.slice(left.length, -right.length).trim()
    }
  }
  return trimmed
}

export const clamp = (value: number, min: number, max: number) =>
  Math.min(max, Math.max(min, value))

// Both Office.js and the generated slide use points. A size change is relative
// to a manual resize in PowerPoint. Width follows the new aspect ratio.
export function place(
  natural: Dimensions,
  page: Dimensions,
  previous?: { frame: Frame; natural: Dimensions },
): Frame {
  const factor = previous
    ? previous.frame.height / previous.natural.height
    : Math.min(1, (page.width * 0.92) / natural.width, (page.height * 0.92) / natural.height)
  const width = natural.width * factor
  const height = natural.height * factor
  const centerX = previous ? previous.frame.left + previous.frame.width / 2 : page.width / 2
  const centerY = previous ? previous.frame.top + previous.frame.height / 2 : page.height / 2
  return { left: centerX - width / 2, top: centerY - height / 2, width, height }
}
