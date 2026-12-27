import { rasterize } from './math/artwork'
import type { Artwork } from './math/types'
import type { Formula } from './model'
import { createSlide } from './office/presentation'

export type Format = 'png' | 'pptx' | 'svg'
export function download(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = filename
  document.body.append(a)
  a.click()
  a.remove()
  setTimeout(() => URL.revokeObjectURL(url), 60000)
}

export async function save(format: Format, formula: Formula, art: Artwork) {
  if (format === 'svg') {
    download(new Blob([art.svg], { type: 'image/svg+xml' }), 'SlideTeX.svg')
    return
  }
  const png = await rasterize(art)
  if (format === 'png') download(png, 'SlideTeX.png')
  else {
    const slide = createSlide(formula, art, new Uint8Array(await png.arrayBuffer()))
    download(
      new Blob([slide], {
        type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      }),
      'SlideTeX.pptx',
    )
  }
}

export async function copyImage(art: Artwork) {
  // Start the clipboard operation in the click gesture, required by Safari.
  // Only paste a PNG. PowerPoint round-tripping uses the add-in or PPTX export.
  if (navigator.clipboard?.write && typeof ClipboardItem !== 'undefined') {
    try {
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': rasterize(art) })])
      return true
    } catch {
      /* a disabled clipboard can still download the file */
    }
  }
  download(await rasterize(art), 'SlideTeX.png')
  return false
}
