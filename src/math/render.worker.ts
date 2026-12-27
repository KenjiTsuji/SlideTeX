import { typeset } from './engine'
import type { RenderRequest, RenderResponse } from './types'

self.onmessage = ({ data }: MessageEvent<RenderRequest>) => {
  const { id, tex, display } = data
  let result: RenderResponse
  try {
    result = { id, image: typeset(tex, display) }
  } catch (error) {
    result = { id, error: error instanceof Error ? error.message : 'Check your equation.' }
  }
  self.postMessage(result)
}
