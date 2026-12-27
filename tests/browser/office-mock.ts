import type { Page } from '@playwright/test'

type OfficeDouble = {
  ids: () => string[]
  tags: (shapeId: string) => Array<{ key: string; value: string }>
  revise: (shapeId: string, tags: Array<{ key: string; value: string }>) => void
  select: (ids: string[], notify?: boolean) => void
  move: (id: string) => void
  ambiguous: () => void
  dropWrites: () => void
  restore: () => void
  list: () => Array<{
    id: string
    centerX: number
    centerY: number
    width: number
    height: number
    type: string
    png: string
    code: string
    tags: number
  }>
}

declare global {
  interface Window {
    slides: OfficeDouble
  }
}

// Test double for the exact Office.js calls made by the task pane. It does
// not exercise PowerPoint or claim to emulate its layout or save engine.
type Start = { legacy: boolean; events: boolean; selected: { key: string; value: string }[] }
function installOffice({ legacy, events, selected }: Start) {
  const listeners = new Set<() => void>()
  const notify = () => listeners.forEach((fn) => fn())
  const load = () => {}
  let active: string[] = []
  let sequence = 0
  let extra = false
  let drop = false
  type Box = { width: number; height: number; left: number; top: number }
  const content: ReturnType<typeof create>[] = []
  function create(type: string, frame: Box) {
    const tags = new Map<string, string>()
    const id = String(++sequence)
    const fill = {
      image: '',
      setImage(data: string) {
        this.image = data
      },
    }
    const shape = {
      ...frame,
      id,
      type,
      name: '',
      rotation: 0,
      altTextDescription: '',
      fill,
      load,
      lineFormat: { visible: true },
      get zOrderPosition(): number {
        return content.findIndex((s) => s.id === id)
      },
      tags: {
        load,
        get items() {
          return Array.from(tags, ([key, value]) => ({ key, value }))
        },
        add: (k: string, v: string) => {
          if (!drop) tags.set(k.toUpperCase(), v.toUpperCase())
        },
        delete: (k: string) => tags.delete(k),
      },
      delete() {
        content.splice(
          content.findIndex((s) => s.id === id),
          1,
        )
      },
      setZOrder(order: string) {
        const idx = content.findIndex((s) => s.id === id)
        const entry = content.splice(idx, 1)[0]!
        content.splice(order === 'SendToBack' ? 0 : idx + 1, 0, entry)
      },
    }
    return shape
  }
  function add(type: string, frame: Box) {
    const fresh = create(type, frame)
    content.push(fresh)
    return fresh
  }
  add('TextBox', { left: 0, top: 0, height: 50, width: 500 })
  if (selected.length) {
    const saved = add('Graphic', { left: 300, top: 225, width: 360, height: 90 })
    selected.forEach(({ key, value }) => saved.tags.add(key, value))
    active = [saved.id]
  }
  const slide = {
    id: '256',
    shapes: {
      load,
      items: content,
      addGeometricShape: (_: string, frame: Box) => add('GeometricShape', frame),
    },
    setSelectedShapes(ids: string[]) {
      active = [...ids]
      notify()
    },
  }
  const context = {
    sync: async () => {},
    presentation: {
      pageSetup: { load, slideWidth: 960, slideHeight: 540 },
      getSelectedSlides: () => ({ load, items: [slide] }),
      getSelectedShapes: () => ({ load, items: content.filter((s) => active.includes(s.id)) }),
    },
  }
  const ok = { status: 'succeeded' }
  const office = {
    onReady: async () => ({ host: 'PowerPoint' }),
    HostType: { PowerPoint: 'PowerPoint' },
    AsyncResultStatus: { Succeeded: 'succeeded' },
    CoercionType: { XmlSvg: 'xmlSvg' },
    EventType: { DocumentSelectionChanged: 'selection' },
    context: {
      requirements: {
        isSetSupported(name: string, version: string) {
          return name === 'ImageCoercion' || !legacy || version === '1.5'
        },
      },
      document: {
        addHandlerAsync(_: string, fn: () => void, callback: (arg: typeof ok) => void) {
          if (events) listeners.add(fn)
          callback({ status: events ? 'succeeded' : 'failed' })
        },
        removeHandlerAsync(_: string, { handler }: { handler: () => void }) {
          listeners.delete(handler)
        },
        setSelectedDataAsync(
          svg: string,
          options: {
            imageLeft: number
            imageTop: number
            imageWidth: number
            imageHeight: number
            coercionType: string
          },
          callback: (arg: typeof ok) => void,
        ) {
          if (!svg.startsWith('<svg') || options.coercionType !== 'xmlSvg')
            throw new Error('Expected SVG')
          const frame = {
            left: options.imageLeft,
            top: options.imageTop,
            width: options.imageWidth,
            height: options.imageHeight,
          }
          const fresh = add('Graphic', frame)
          if (extra) add('Image', frame)
          extra = false
          slide.setSelectedShapes([fresh.id])
          callback(ok)
        },
      },
    },
  }
  Object.assign(window, {
    Office: office,
    PowerPoint: { run: (fn: (ctx: unknown) => Promise<unknown>) => fn(context) },
  })
  window.slides = {
    ids: () => [...active],
    tags: (id) => content.find((s) => s.id === id)!.tags.items,
    revise(id, tags) {
      const shape = content.find((s) => s.id === id)!
      for (const { key, value } of tags) shape.tags.add(key, value)
      notify()
    },
    select(ids, send = true) {
      active = ids
      if (send) notify()
    },
    move(id) {
      const shape = content.find((s) => s.id === id)!
      shape.width *= 1.5
      shape.height *= 1.5
      shape.left = 300 - shape.width / 2
      shape.top = 125 - shape.height / 2
      notify()
    },
    ambiguous() {
      extra = true
    },
    dropWrites() {
      drop = true
    },
    restore() {
      notify()
    },
    list: () =>
      content.map((shape) => ({
        id: shape.id,
        type: shape.type,
        code: shape.altTextDescription,
        tags: shape.tags.items.length,
        png: shape.fill.image.slice(0, 16),
        centerX: shape.left + shape.width / 2,
        centerY: shape.top + shape.height / 2,
        width: shape.width,
        height: shape.height,
      })),
  }
}
export async function taskPane(
  page: Page,
  {
    legacy = false,
    events = true,
    width = 350,
    selected = [],
  }: Partial<Start> & { width?: number } = {},
) {
  await page.setViewportSize({ width, height: 735 })
  await page.route('https://appsforoffice.microsoft.com/**', (route) =>
    route.fulfill({ contentType: 'application/javascript', body: '/* Test host only */' }),
  )
  await page.addInitScript(installOffice, { legacy, events, selected })
  await page.goto('/taskpane.html')
  await page.locator('.stage img').waitFor()
}
