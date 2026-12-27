import RenderWorker from './render.worker?worker&inline'
import type { RenderRequest, RenderResponse, RenderResult } from './types'

const cache = new Map<string, RenderResult>()
let worker: Worker | undefined
let nextId = 0
interface Job {
  request: RenderRequest
  key: string
  done: (result: RenderResult) => void
  preview: boolean
}
const waiting: Job[] = []
let running: Job | undefined
let timeout: number

export const renderKey = (tex: string, display: boolean) => (display ? 'D' : 'I') + tex
export function cached(tex: string, display: boolean) {
  return cache.get(renderKey(tex, display))
}

function finish(result: RenderResult) {
  clearTimeout(timeout)
  const job = running
  if (!job) return
  running = undefined
  if ('image' in result) {
    cache.set(job.key, result)
    if (cache.size > 48) cache.delete(cache.keys().next().value!)
  }
  job.done(result)
  startNext()
}

function reset(error: string) {
  worker?.terminate()
  worker = undefined
  finish({ error })
}

// Only the active job has a timer. A pathological macro can be interrupted
// without hanging the editor or causing queued templates to time out.
function startNext() {
  if (running || !waiting.length) return
  const job = waiting.shift()!
  running = job
  const hit = cache.get(job.key)
  if (hit) return finish(hit)
  try {
    if (!worker) {
      const instance = new RenderWorker()
      worker = instance
      instance.onmessage = ({ data }: MessageEvent<RenderResponse>) => {
        if (running?.request.id === data.id) finish(data)
      }
      instance.onerror = () => {
        if (instance === worker) reset('Could not start the math engine. Try again.')
      }
    }
    timeout = window.setTimeout(() => reset('Rendering timed out. Try a shorter equation.'), 4000)
    worker.postMessage(job.request)
  } catch {
    reset('This browser cannot run the math engine. Check your browser settings.')
  }
}

export function render(tex: string, display: boolean, preview = false): Promise<RenderResult> {
  const key = renderKey(tex, display)
  const hit = cache.get(key)
  if (hit) return Promise.resolve(hit)
  return new Promise((done) => {
    const job: Job = { key, request: { id: ++nextId, tex, display }, done, preview }
    if (preview) {
      const index = waiting.findIndex((other) => other.preview)
      if (index !== -1) waiting.splice(index, 1)[0]!.done({ error: 'Updating preview' })
      waiting.unshift(job)
    } else {
      waiting.push(job)
    }
    startNext()
  })
}
