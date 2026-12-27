import { validFormula, type Formula } from '../model'
import type { Artwork, Typeset } from './types'

export function makeArtwork(image: Typeset, formula: Formula): Artwork {
  if (!validFormula(formula)) throw new Error('Check your equation, font size and color.')
  const width = image.width * formula.size
  const height = image.height * formula.size
  const body = image.body.replaceAll('="currentColor"', `="${formula.color}"`)
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width.toFixed(3)}pt" height="${height.toFixed(3)}pt" viewBox="${image.viewBox}">${body}</svg>`
  return { width, height, svg }
}

export function svgUrl(svg: string) {
  return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
}

// A 32 pt formula renders at up to 192 pixels/em. Cap both dimensions and
// area so a long expression can't exhaust a WebView's canvas memory.
export function rasterDimensions({ width, height }: Artwork) {
  const scale = Math.min(6, 4096 / width, 4096 / height, Math.sqrt(8_000_000 / (width * height)))
  return {
    width: Math.max(1, Math.round(width * scale)),
    height: Math.max(1, Math.round(height * scale)),
  }
}

export async function rasterize(artwork: Artwork): Promise<Blob> {
  const img = new Image()
  const { width, height } = rasterDimensions(artwork)
  // Render at target resolution even on browsers that cache the intrinsic bitmap.
  img.src = svgUrl(
    artwork.svg.replace(/width="[^"]+" height="[^"]+"/, `width="${width}" height="${height}"`),
  )
  await img.decode()
  const canvas = document.createElement('canvas')
  canvas.width = width
  canvas.height = height
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('Could not create an image.')
  ctx.drawImage(img, 0, 0, width, height)
  return new Promise((resolve, reject) =>
    canvas.toBlob(
      (blob) => (blob ? resolve(blob) : reject(new Error('Could not create a PNG.'))),
      'image/png',
    ),
  )
}

export async function base64PNG(artwork: Artwork) {
  const file = await rasterize(artwork)
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader()
    reader.onerror = () => reject(reader.error)
    reader.onload = () => resolve(String(reader.result).split(',')[1]!)
    reader.readAsDataURL(file)
  })
}
