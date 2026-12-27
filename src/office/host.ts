import { place, sameFormula, type Dimensions, type Formula, type Frame } from '../model'
import { base64PNG } from '../math/artwork'
import type { Artwork } from '../math/types'
import { decodeTags, recordData, writeTags, type RecordData, type NamedTag } from './metadata'

export interface Target {
  slideId: string
  shapeId: string
  data: RecordData
}

export interface Selection {
  slideId: string
  target: Target | null
  multiple: boolean
}

export interface Capabilities {
  fill: boolean
  svg: boolean
  pageSetup: boolean
}

export const changed = 'The selection or source changed. Select the equation again.'

function readTags(shape: PowerPoint.Shape): NamedTag[] {
  return shape.tags.items.map(({ key, value }) => ({ key, value }))
}

function verifySource(shape: PowerPoint.Shape, expected: RecordData) {
  let saved: RecordData | null
  try {
    saved = decodeTags(readTags(shape))
  } catch {
    saved = null
  }
  if (
    !saved ||
    !sameFormula(expected.formula, saved.formula) ||
    saved.kind !== expected.kind ||
    saved.natural.width !== expected.natural.width ||
    saved.natural.height !== expected.natural.height
  )
    throw new Error(
      'PowerPoint could not verify the saved LaTeX. Keep your draft and check the slide.',
    )
}

function frameOf({ width, height, left, top }: PowerPoint.Shape): Frame {
  return { width, height, left, top }
}

export function sameTarget(a: Target, b: Target) {
  return (
    a.slideId === b.slideId &&
    a.shapeId === b.shapeId &&
    a.data.kind === b.data.kind &&
    sameFormula(a.data.formula, b.data.formula) &&
    a.data.natural.width === b.data.natural.width &&
    a.data.natural.height === b.data.natural.height
  )
}

// Never rely on a shape ID alone (IDs repeat across slides). Read the current
// selection in the transaction that writes it, including the original source.
async function inspect(context: PowerPoint.RequestContext) {
  const slides = context.presentation.getSelectedSlides()
  const shapes = context.presentation.getSelectedShapes()
  slides.load('items/id')
  shapes.load('items/id,items/left,items/top,items/width,items/height,items/type')
  await context.sync()
  const slide = slides.items[0]
  if (!slide) throw new Error('Select a slide in editing view.')
  const shape = shapes.items.length === 1 ? shapes.items[0] : undefined
  let target: Target | null = null
  let tags: NamedTag[] = []
  if (shape) {
    shape.tags.load('items/key,items/value')
    await context.sync()
    tags = readTags(shape)
    const data = decodeTags(tags)
    if (data) target = { slideId: slide.id, shapeId: shape.id, data }
  }
  return {
    slide,
    shape,
    tags,
    selection: {
      slideId: slide.id,
      target,
      multiple: shapes.items.length > 1 || slides.items.length > 1,
    },
  }
}

function setMetadata(
  shape: PowerPoint.Shape,
  data: RecordData,
  oldTags: NamedTag[],
  alternateText: boolean,
) {
  writeTags(shape.tags, data, oldTags)
  if (alternateText) {
    shape.altTextTitle = 'SlideTeX'
    shape.altTextDescription = data.formula.tex
  }
}

function pageSize(presentation: PowerPoint.Presentation, canRead: boolean): Dimensions {
  if (!canRead) return { width: 720, height: 540 }
  return { width: presentation.pageSetup.slideWidth, height: presentation.pageSetup.slideHeight }
}

function insertSvg(svg: string, frame: Frame) {
  return new Promise<void>((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(
      svg,
      {
        coercionType: Office.CoercionType.XmlSvg,
        imageHeight: frame.height,
        imageWidth: frame.width,
        imageLeft: frame.left,
        imageTop: frame.top,
      },
      (result) =>
        result.status === Office.AsyncResultStatus.Succeeded
          ? resolve()
          : reject(new Error('Could not insert the SVG. Check that the presentation is editable.')),
    )
  })
}

interface SvgPlan {
  slideId: string
  ids: Set<string>
  frame: Frame
  original?: Frame
  expected: Target | null
}

// The common API that inserts SVG returns no shape ID. Only tag the one
// new picture on the original slide. If the result is ambiguous, keep the
// old equation intact. Never use the last shape or delete the selection.
async function finishSvg(plan: SvgPlan, data: RecordData, caps: Capabilities): Promise<Target> {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.getSelectedSlides()
    slides.load('items/id')
    await context.sync()
    const slide = slides.items[0]
    if (!slide || slide.id !== plan.slideId) throw new Error(changed)
    const shapes = slide.shapes
    shapes.load('items/id,items/type,items/left,items/top,items/width,items/height')
    await context.sync()
    const added = shapes.items.filter((shape) => !plan.ids.has(shape.id))
    const fresh = added[0]
    if (added.length !== 1 || !fresh || !['Image', 'Graphic', 'Unsupported'].includes(fresh.type)) {
      throw new Error('Could not identify the new SVG. Check the slide before trying again.')
    }
    const old = plan.expected && shapes.items.find((s) => s.id === plan.expected!.shapeId)
    fresh.tags.load('items/key,items/value')
    old?.tags.load('items/key,items/value')
    if (old && caps.fill) old.load('zOrderPosition')
    if (old && caps.pageSetup) old.load('rotation')
    await context.sync()
    if (fresh.tags.items.length) throw new Error(changed)
    if (plan.expected) {
      if (!old || !plan.original) throw new Error(changed)
      const existing = decodeTags(readTags(old))
      if (
        !existing ||
        !sameTarget(plan.expected, { slideId: slide.id, shapeId: old.id, data: existing }) ||
        JSON.stringify(frameOf(old)) !== JSON.stringify(plan.original)
      )
        throw new Error(changed)
    }
    fresh.name = `SlideTeX ${fresh.id}`
    fresh.left = plan.frame.left
    fresh.top = plan.frame.top
    fresh.width = plan.frame.width
    fresh.height = plan.frame.height
    if (old && caps.pageSetup) fresh.rotation = old.rotation
    setMetadata(fresh, data, [], caps.pageSetup)
    await context.sync()
    // A failed write must never remove the old copy.
    fresh.tags.load('items/key,items/value')
    await context.sync()
    verifySource(fresh, data)
    if (old) {
      if (caps.fill) {
        fresh.setZOrder('SendToBack')
        for (let i = 0; i < old.zOrderPosition; i++) fresh.setZOrder('BringForward')
      }
      old.delete()
    }
    slide.setSelectedShapes([fresh.id])
    await context.sync()
    return { slideId: slide.id, shapeId: fresh.id, data }
  })
}

export class OfficeHost {
  constructor(readonly caps: Capabilities) {}

  read(): Promise<Selection> {
    return PowerPoint.run(async (context) => (await inspect(context)).selection)
  }

  listen(onChange: () => void, onError: () => void) {
    const event = Office.EventType.DocumentSelectionChanged
    const doc = Office.context.document
    doc.addHandlerAsync(event, onChange, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) onError()
    })
    return () => doc.removeHandlerAsync(event, { handler: onChange })
  }

  async clearSelection() {
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.getSelectedSlides()
      slides.load('items/id')
      await context.sync()
      slides.items[0]?.setSelectedShapes([])
      await context.sync()
    })
  }

  async write(
    formula: Formula,
    art: Artwork,
    selected: Target | null,
    kind: RecordData['kind'],
    slideId: string,
    copy = false,
  ): Promise<Target> {
    const expected = copy ? null : selected
    const caps = this.caps
    if (kind === 'fill' && !caps.fill)
      throw new Error(
        'This version of PowerPoint cannot update image fills. Insert a new SVG instead.',
      )
    if (kind === 'svg' && !caps.svg)
      throw new Error('This version of PowerPoint cannot insert SVG images.')
    const data = recordData(formula, art, kind)
    const png = kind === 'fill' ? await base64PNG(art) : null
    const result: Target | SvgPlan = await PowerPoint.run(async (context) => {
      if (caps.pageSetup) context.presentation.pageSetup.load('slideWidth,slideHeight')
      const { slide, shape, selection, tags } = await inspect(context)
      if (
        slideId !== slide.id ||
        selection.multiple ||
        (selected
          ? !selection.target || !shape || !sameTarget(selected, selection.target)
          : !!selection.target)
      )
        throw new Error(changed)
      const page = pageSize(context.presentation, caps.pageSetup)
      const original = expected && shape ? frameOf(shape) : undefined
      const frame = place(
        art,
        page,
        expected && original ? { frame: original, natural: expected.data.natural } : undefined,
      )
      if (!png) {
        slide.shapes.load('items/id')
        await context.sync()
        return {
          slideId: slide.id,
          ids: new Set(slide.shapes.items.map((s) => s.id)),
          frame,
          original,
          expected,
        }
      }
      // A rectangle with an image fill can be changed in place. This preserves
      // the ID, z-order, rotation, hyperlinks and animation references.
      if (expected && shape?.type !== 'GeometricShape') throw new Error(changed)
      const rect = expected && shape ? shape : slide.shapes.addGeometricShape('Rectangle', frame)
      if (expected) {
        rect.width = frame.width
        rect.height = frame.height
        rect.left = frame.left
        rect.top = frame.top
      } else {
        rect.lineFormat.visible = false
        rect.name = 'SlideTeX'
      }
      rect.fill.setImage(png)
      setMetadata(rect, data, expected ? tags : [], caps.pageSetup)
      rect.load('id')
      rect.tags.load('items/key,items/value')
      await context.sync()
      verifySource(rect, data)
      if (!expected) {
        slide.setSelectedShapes([rect.id])
        await context.sync()
      }
      return { slideId: slide.id, shapeId: rect.id, data }
    })
    if ('shapeId' in result) return result
    await insertSvg(art.svg, result.frame)
    return finishSvg(result, data, caps)
  }
}

export async function connect(): Promise<OfficeHost> {
  if (typeof Office === 'undefined')
    throw new Error('Office.js could not load. Check your connection.')
  const info = await Office.onReady()
  if (info.host !== Office.HostType.PowerPoint) throw new Error('Open this pane from PowerPoint.')
  const req = Office.context.requirements
  if (!req.isSetSupported('PowerPointApi', '1.5'))
    throw new Error('PowerPointApi 1.5 or newer is required.')
  const caps: Capabilities = {
    fill: req.isSetSupported('PowerPointApi', '1.8'),
    pageSetup: req.isSetSupported('PowerPointApi', '1.10'),
    svg: req.isSetSupported('ImageCoercion', '1.2'),
  }
  if (!caps.fill && !caps.svg)
    throw new Error('Use a version of PowerPoint with support for image insertion.')
  return new OfficeHost(caps)
}
