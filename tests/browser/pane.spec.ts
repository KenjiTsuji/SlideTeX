import { expect, test, type Page } from '@playwright/test'
import { taskPane } from './office-mock'
import { readFileSync } from 'node:fs'
import { strFromU8, unzipSync } from 'fflate'
import { DOMParser } from '@xmldom/xmldom'
import { decodeTags } from '../../src/office/metadata'

function exampleTags(i: number) {
  const parts = unzipSync(readFileSync('public/SlideTeX-Example.pptx'))
  const doc = new DOMParser().parseFromString(
    strFromU8(parts[`ppt/tags/tag${i}.xml`]!),
    'application/xml',
  )
  return Array.from(doc.getElementsByTagName('p:tag'), (el) => ({
    key: el.getAttribute('name')!,
    value: el.getAttribute('val')!,
  }))
}

const list = (page: Page) => page.evaluate(() => window.slides.list())
const select = (page: Page, ids: string[]) => page.evaluate((ids) => window.slides.select(ids), ids)
const first = async (page: Page) => {
  await expect(page.locator('.submit')).toBeEnabled()
  await page.locator('.submit').click()
  await expect(page.locator('.submit')).toContainText('Update equation')
  await expect(page.locator('.submit')).toBeEnabled()
}

test('inserts, selects, scales and updates the same tagged shape', async ({ page }) => {
  await taskPane(page, { width: 320 })
  await first(page)
  const [original, created] = await list(page)
  expect(created).toMatchObject({ id: '2', type: 'GeometricShape', centerX: 480, centerY: 270 })
  expect(created!.png).toMatch(/^iVBORw/)
  expect(created!.tags).toBeGreaterThan(1)
  await page.evaluate(() => window.slides.move('2'))
  await page.locator('.cm-content').fill('x^2+y^2=z^2')
  await page.getByRole('button', { name: 'Blue', exact: true }).click()
  await page.locator('.submit').click()
  await expect.poll(async () => (await list(page))[1]?.code).toBe('x^2+y^2=z^2')
  const after = await list(page)
  expect(after).toHaveLength(2)
  expect(after[0]).toEqual(original)
  expect(after[1]).toMatchObject({ id: '2', centerX: 300, centerY: 125 })
  await select(page, ['1'])
  await expect(page.locator('.submit')).toContainText('Insert')
  await select(page, ['2'])
  await expect(page.locator('.cm-content')).toHaveText('x^2+y^2=z^2')
  await expect(page.getByRole('button', { name: 'Blue', exact: true })).toHaveAttribute(
    'aria-pressed',
    'true',
  )
})

test('changing selection keeps local drafts and blocks a stale update', async ({ page }) => {
  await taskPane(page)
  await first(page)
  const previous = await list(page)
  await page.locator('.cm-content').fill('a+b')
  await select(page, ['1'])
  await expect(page.locator('.submit')).toContainText('Insert equation')
  await page.locator('.cm-content').fill('x+y')
  await select(page, ['2'])
  await expect(page.locator('.cm-content')).toHaveText('a+b')
  await select(page, ['1', '2'])
  await expect(page.locator('.submit')).toBeDisabled()
  await expect(page.getByText('Select one equation to edit.')).toBeVisible()
  await select(page, ['2'])
  await expect(page.locator('.cm-content')).toHaveText('a+b')
  await expect(page.locator('.submit')).toBeEnabled()
  await page.evaluate(() => window.slides.select(['1'], false))
  await page.locator('.submit').click()
  await expect(page.locator('.warning-message')).toContainText('The selection or source')
  expect(await list(page)).toEqual(previous)
})

test('automatic and explicit selection changes read the saved source again', async ({ page }) => {
  await taskPane(page, { events: false })
  await first(page)
  await page.getByRole('button', { name: 'New' }).click()
  await expect(page.locator('.submit')).toContainText('Insert equation')
  await select(page, ['2'])
  await page.getByRole('button', { name: 'Reload selection' }).click()
  await expect(page.locator('.submit')).toContainText('Update equation')
  await expect(page.locator('.cm-content')).toContainText('\\int')
})

test('SVG fallback replaces only the verified original', async ({ page }) => {
  await taskPane(page, { legacy: true })
  await first(page)
  const [untouched, graphic] = await list(page)
  expect(graphic).toMatchObject({ type: 'Graphic', centerX: 360, centerY: 270 })
  await page.locator('.cm-content').fill('E=mc^2')
  await page.locator('.submit').click()
  await expect.poll(async () => (await list(page))[1]?.id).toBe('3')
  const next = await list(page)
  expect(next).toHaveLength(2)
  expect(next[0]).toEqual(untouched)
  expect(next[1]!.tags).toBeGreaterThan(1)
  await select(page, [])
  await expect(page.locator('.submit')).toContainText('Insert')
  await select(page, ['3'])
  await expect(page.locator('.cm-content')).toHaveText('E=mc^2')
  await page.evaluate(() => window.slides.ambiguous())
  await page.locator('.cm-content').fill('E=42')
  await page.locator('.submit').click()
  await expect(page.locator('.warning-message')).toContainText('identify the new SVG')
  expect((await list(page)).slice(0, 2)).toEqual(next)
})

test('task pane fits typical PowerPoint widths', async ({ page }) => {
  await taskPane(page)
  for (const width of [280, 320, 350, 400, 510, 699]) {
    await page.setViewportSize({ width, height: 690 })
    const dimensions = await page.evaluate(() => ({
      width: document.documentElement.scrollWidth,
      bottom: document.querySelector('.submit')!.getBoundingClientRect().bottom,
    }))
    expect(dimensions.width).toBeLessThanOrEqual(width)
    expect(dimensions.bottom).toBeLessThan(690)
  }
})

test('opening the pane with the example selected restores and updates the saved source', async ({
  page,
}) => {
  await taskPane(page, { selected: exampleTags(1) })
  await expect(page.locator('.submit')).toContainText('Update equation')
  await expect(page.locator('.cm-content')).toHaveText('e^{i\\pi}+1=0')
  await expect(page.getByLabel('Font size', { exact: true })).toHaveValue('78')
  await expect(page.getByRole('button', { name: 'White', exact: true })).toHaveAttribute(
    'aria-pressed',
    'true',
  )
  const source = 'e^{i\\pi}=-1'
  await page.locator('.cm-content').fill(source)
  await page.locator('.cm-content').press('Control+Enter')
  await expect.poll(async () => page.evaluate(() => window.slides.ids())).toEqual(['3'])
  const tags = await page.evaluate(() => window.slides.tags('3'))
  expect(decodeTags(tags)?.formula).toMatchObject({ tex: source, color: '#FFFFFF', size: 78 })
  await expect(page.locator('.submit')).toContainText('Update equation')
})

test('a concurrent edit stays protected until the saved version is explicitly reloaded', async ({
  page,
}) => {
  await taskPane(page, { selected: exampleTags(1) })
  await expect(page.locator('.submit')).toContainText('Update equation')
  const editor = page.locator('.cm-content')
  await editor.fill('my + draft')
  await page.evaluate((tags) => window.slides.revise('2', tags), exampleTags(2))
  await expect(page.locator('.warning-message')).toContainText('changed elsewhere')
  await expect(page.locator('.submit')).toBeDisabled()
  await select(page, ['1'])
  await expect(page.locator('.submit')).toContainText('Insert equation')
  await select(page, ['2'])
  await expect(editor).toHaveText('my + draft')
  await expect(page.locator('.submit')).toBeDisabled()
  await page.getByRole('button', { name: 'Reload selection' }).click()
  await expect(editor).toContainText('\\int_{-\\infty}')
  await expect(page.locator('.submit')).toBeEnabled()
})

test('inserting a copy leaves the original tags untouched and rejects stale destinations', async ({
  page,
}) => {
  await taskPane(page)
  await first(page)
  const original = await page.evaluate(() => window.slides.tags('2'))
  await page.locator('.cm-content').fill('D=1')
  await page.getByRole('button', { name: 'More export options' }).click()
  await page.getByRole('button', { name: 'Insert as a new equation' }).click()
  await expect.poll(async () => page.evaluate(() => window.slides.ids())).toEqual(['3'])
  expect(await page.evaluate(() => window.slides.tags('2'))).toEqual(original)
  expect(decodeTags(await page.evaluate(() => window.slides.tags('3')))?.formula.tex).toBe('D=1')
  await page.getByRole('button', { name: 'New', exact: true }).click()
  await expect(page.locator('.submit')).toContainText('Insert equation')
  await page.locator('.cm-content').fill('B=1')
  await page.evaluate(() => window.slides.select(['2'], false))
  await page.locator('.submit').click()
  await expect(page.locator('.warning-message')).toContainText('selection or source changed')
  expect(await list(page)).toHaveLength(3)
  expect(await page.evaluate(() => window.slides.tags('2'))).toEqual(original)
})

test('does not report success or delete an SVG if the host loses tag writes', async ({ page }) => {
  await taskPane(page, { selected: exampleTags(2) })
  await expect(page.locator('.submit')).toContainText('Update equation')
  await page.evaluate(() => window.slides.dropWrites())
  await page.locator('.cm-content').fill('x=100')
  await page.locator('.submit').click()
  await expect(page.locator('.warning-message')).toContainText('could not verify')
  await expect(page.locator('.cm-content')).toHaveText('x=100')
  expect(await page.evaluate(() => window.slides.tags('2'))).toEqual(exampleTags(2))
})

test('detects missing source tags on a new image fill', async ({ page }) => {
  await taskPane(page)
  await page.evaluate(() => window.slides.dropWrites())
  await page.locator('.submit').click()
  await expect(page.locator('.warning-message')).toContainText('could not verify')
  await expect(page.locator('.submit')).toBeDisabled()
  await expect(page.locator('.cm-content')).toContainText('\\int')
})

test('shows English controls and uses Command+Enter on a simulated Mac', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(navigator, 'platform', { value: 'MacIntel' })
    Object.defineProperty(navigator, 'language', { value: 'ja-JP' })
  })
  await taskPane(page)
  await expect(page.locator('html')).toHaveAttribute('lang', 'en')
  await expect(page.locator('.submit')).toContainText('Insert equation')
  await expect(page.locator('.submit kbd')).toHaveText('⌘ + Enter')
  await expect(page.locator('.submit')).toBeEnabled()
  const editor = page.locator('.cm-content')
  await editor.fill('f(x)=x^2')
  await editor.press('Meta+Enter')
  await expect(page.locator('.submit')).toContainText('Update equation')
  await editor.fill('f(x)=x^3')
  await editor.press('Meta+Enter')
  await expect.poll(async () => (await list(page))[1]?.code).toBe('f(x)=x^3')
  expect(await list(page)).toHaveLength(2)
})
