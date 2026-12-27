import type { Dimensions } from '../model'

export interface Typeset extends Dimensions {
  // MathJax uses 1000 units per em. Store the dimensions in em so a size
  // or color change doesn't start another TeX conversion.
  body: string
  viewBox: string
}

export interface Artwork extends Dimensions {
  svg: string
}

export interface RenderRequest {
  id: number
  tex: string
  display: boolean
}
export type RenderResult = { image: Typeset } | { error: string }
export type RenderResponse = { id: number } & RenderResult
