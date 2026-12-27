import { test, expect, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { pathToFileURL } from 'node:url'
import { unzipSync, strFromU8 } from 'fflate'
import sharp from 'sharp'

const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true })
const input = (page: Page) => page.getByRole('textbox', { name: 'LaTeX input' })
const preview = (page: Page) => page.getByRole('img', { name: 'Equation preview' })
const ready = async (page: Page) => {
  await page.goto('/')
  await expect(page.locator('.submit')).toBeEnabled()
  await expect(preview(page)).toBeVisible()
}

test('input, selection, snippets, undo, error recovery, and symbol palette', async ({ page }) => {
  await ready(page)
  const original = await preview(page).getAttribute('src')
  await input(page).fill('x+1')
  await expect(page.locator('.submit')).toBeEnabled()
  await expect(preview(page)).not.toHaveAttribute('src', original!)
  await input(page).press('Control+a')
  await button(page, 'Fraction').click()
  await page.keyboard.type('2')
  await expect(input(page)).toHaveText('\\frac{x+1}{2}')
  await button(page, 'New').click()
  await input(page).pressSequentially('\\fr', { delay: 20 })
  await expect(page.locator('.cm-tooltip-autocomplete')).toBeVisible()
  await input(page).press('Tab')
  await expect(input(page)).toHaveText('\\frac{a}{b}')
  await page.keyboard.type('100')
  await page.keyboard.press('Tab')
  await page.keyboard.type('5')
  await expect(input(page)).toHaveText('\\frac{100}{5}')
  await expect(page.locator('.submit')).toBeEnabled()
  const valid = await preview(page).getAttribute('src')
  await input(page).fill('\\invalidCommand')
  await expect(page.locator('.submit')).toBeDisabled()
  await expect(page.locator('.render-error')).toContainText('\\invalidCommand')
  await expect(preview(page)).toHaveAttribute('src', valid!)
  await button(page, 'Undo').click()
  await expect(page.locator('.render-error')).toHaveCount(0)
  await button(page, 'Insert symbol').click()
  await button(page, 'Ω').click()
  await expect(input(page)).toContainText('\\Omega')
  await expect(page.locator('.submit')).toBeEnabled()
})

test('preserves configured equation through a real slide archive and extracts it again', async ({
  page,
}, testInfo) => {
  await ready(page)
  const tex = String.raw`\text{速度} = \frac{\Delta x}{\Delta t}`
  await input(page).fill(tex)
  await button(page, 'White').click()
  await page.getByRole('textbox', { name: 'Font size' }).fill('40')
  await page.getByLabel('Math style').selectOption('inline')
  await expect(page.locator('.stage')).toHaveClass(/stage-dark/)
  const download = page.waitForEvent('download')
  await page.locator('.submit').click()
  const deck = await download
  expect(deck.suggestedFilename()).toBe('SlideTeX.pptx')
  const path = testInfo.outputPath('SlideTeX.pptx')
  await deck.saveAs(path)
  const parts = unzipSync(await readFile(path))
  const slide = strFromU8(parts['ppt/slides/slide1.xml']!)
  expect(slide).toContain('<p:bg>')
  expect(slide).toContain('速度')
  expect(strFromU8(parts['ppt/media/equation.svg']!)).toContain('#FFFFFF')
  const pixels = await sharp(parts['ppt/media/equation.png']!).stats()
  expect(pixels.isOpaque).toBe(false)
  expect(pixels.channels[3]!.max).toBeGreaterThan(200)
  await button(page, 'New').click()
  await button(page, 'Black').click()
  await page.getByLabel('Open PowerPoint file').setInputFiles(path)
  await expect(input(page)).toHaveText(tex)
  await expect(button(page, 'White')).toHaveAttribute('aria-pressed', 'true')
  await expect(page.getByLabel('Math style')).toHaveValue('inline')
  await expect(page.getByRole('textbox', { name: 'Font size' })).toHaveValue('40')
})

test('exports clean vector and transparent PNG copies', async ({ page }) => {
  await ready(page)
  for (const type of ['SVG', 'PNG']) {
    await button(page, 'More export options').click()
    const promise = page.waitForEvent('download')
    await button(page, 'Save as ' + type).click()
    const download = await promise
    expect(download.suggestedFilename()).toBe('SlideTeX.' + type.toLowerCase())
    const img = await readFile(await download.path())
    if (type === 'SVG') {
      expect(img.toString()).toContain('viewBox')
      expect(img.toString()).not.toMatch(/data-latex|<script|<use |href=|currentColor/)
    }
    const meta = await sharp(img).metadata()
    expect(meta.hasAlpha).toBe(true)
    expect(meta.width).toBeGreaterThan(type === 'PNG' ? 900 : 160)
  }
})

test('renders all templates, switches categories and restores favorites and history', async ({
  page,
}) => {
  await ready(page)
  await page.locator('.more-templates').click()
  await expect(page.locator('.template img')).toHaveCount(24)
  await page.getByLabel('Category').selectOption('Linear algebra')
  await expect(page.locator('.template')).toHaveCount(4)
  await page.locator('.library').getByRole('button', { name: 'Matrix', exact: true }).click()
  await expect(input(page)).toContainText('\\begin{pmatrix}')
  await button(page, 'Add to favorites').click()
  const download = page.waitForEvent('download')
  await page.locator('.submit').click()
  await download
  await page.reload()
  await button(page, 'Favorites').click()
  await expect(page.locator('.template img')).toHaveCount(1)
  await page.locator('.use-template').click()
  await expect(input(page)).toContainText('\\begin{pmatrix}')
  await button(page, 'History').click()
  await expect(page.locator('.template img')).toHaveCount(1)
  await button(page, 'Clear history').click()
  await button(page, 'Clear all').click()
  await expect(page.locator('.template')).toHaveCount(0)
})

test('handles fast submission and a corrupt file without losing valid input', async ({ page }) => {
  await ready(page)
  const download = page.waitForEvent('download')
  await input(page).fill('a=1.2345')
  await input(page).press('Control+Enter')
  const bytes = unzipSync(await readFile(await (await download).path()))
  expect(strFromU8(bytes['ppt/slides/slide1.xml']!)).toContain('a=1.2345')
  await page.getByLabel('Open PowerPoint file').setInputFiles({
    name: 'invalid.pptx',
    mimeType: 'application/zip',
    buffer: Buffer.from('invalid'),
  })
  await expect(page.getByRole('alert')).toBeVisible()
  await expect(input(page)).toHaveText('a=1.2345')
})

test('does not require a network after the first HTML response and fits narrow screens', async ({
  page,
}) => {
  const remote: string[] = []
  page.on('request', (req) => {
    if (req.url().startsWith('https://')) remote.push(req.url())
  })
  await ready(page)
  await page.context().setOffline(true)
  await input(page).fill('\\sqrt{2}')
  await expect(page.locator('.submit')).toBeEnabled()
  for (const width of [320, 375, 600, 768, 850, 950, 1280]) {
    await page.setViewportSize({ width, height: 825 })
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
      width,
    )
  }
  expect(remote).toEqual([])
})

test('opens the actual standalone file in WebKit', async ({ page, browserName }) => {
  test.skip(browserName !== 'webkit', 'Managed Chromium blocks file URL navigation.')
  await page.context().setOffline(true)
  await page.goto(pathToFileURL('dist/index.html').href)
  await expect(preview(page)).toBeVisible()
  await input(page).fill('E=mc^2')
  await expect(page.locator('.submit')).toBeEnabled()
})
