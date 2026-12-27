import { test, expect, type Page } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { strFromU8, unzipSync } from 'fflate'
import pptxgen from 'pptxgenjs'

const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true })
const slide = (page: Page, n: number) =>
  page.getByRole('checkbox', { name: 'Select slide ' + n, exact: true })
const labels = (page: Page) => page.locator('.row .num').allTextContents()
const example = ['1/4', '2/4', '2/4', '—', '3/4', '4/4', 'A1/2', 'A2/2']
const input = (page: Page) => page.locator('input[type=file]')
async function save(page: Page, name = 'Save a copy') {
  const down = page.waitForEvent('download')
  await button(page, name).click()
  const result = await down
  expect(await result.failure()).toBeNull()
  return {
    name: result.suggestedFilename(),
    buffer: readFileSync(await result.path()),
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  }
}
test('self-contained demo works without network access', async ({ page, context, browserName }) => {
  const requests: string[] = []
  page.on('request', (req) => {
    if (req.url().startsWith('http')) requests.push(req.url())
  })
  await context.setOffline(true)
  // Managed Chromium blocks file: navigation. Load the same file as markup.
  if (browserName === 'webkit') await page.goto(pathToFileURL(resolve('dist/index.html')).href)
  else await page.setContent(readFileSync('dist/index.html', 'utf8'))
  await expect(page.getByRole('heading', { name: 'SlideCount-Example.pptx' })).toBeVisible()
  expect(await labels(page)).toEqual(example)
  await expect(page.locator('.slide-preview')).toHaveAccessibleName('Slide 2 · 2/4')
  await page.getByRole('switch', { name: 'Skip hidden slides' }).click()
  expect(await labels(page)).toEqual(['1/5', '2/5', '2/5', '3/5', '4/5', '5/5', 'A1/2', 'A2/2'])
  await page.getByRole('switch', { name: 'Skip first slide' }).click()
  await page.getByRole('switch', { name: 'Add “A” to appendix numbers' }).click()
  expect(await labels(page)).toEqual(['—', '1/4', '1/4', '2/4', '3/4', '4/4', '1/2', '2/2'])
  const copy = await save(page)
  expect(copy.name).toBe('SlideCount-Example-SlideCount.pptx')
  await input(page).setInputFiles(copy)
  await expect(page.getByRole('heading', { name: copy.name })).toBeVisible()
  expect(await labels(page)).toEqual(['—', '1/4', '1/4', '2/4', '3/4', '4/4', '1/2', '2/2'])
  expect(requests).toEqual([])
})
test('group, split, undo, redo, include and relocate an appendix', async ({ page }) => {
  await page.goto('/')
  await slide(page, 2).check()
  await slide(page, 3).check()
  await button(page, 'Ungroup').click()
  expect(await labels(page)).toEqual(['1/5', '2/5', '3/5', '—', '4/5', '5/5', 'A1/2', 'A2/2'])
  await button(page, 'Undo').click()
  expect(await labels(page)).toEqual(example)
  await button(page, 'Redo').click()
  await button(page, 'Group').click()
  expect(await labels(page)).toEqual(example)
  await button(page, 'Clear selection').click()
  await slide(page, 5).check()
  await slide(page, 6).click({ modifiers: ['Shift'] })
  await expect(page.getByText('2 selected')).toBeVisible()
  await button(page, 'Exclude').click()
  expect(await labels(page)).toEqual(['1/2', '2/2', '2/2', '—', '—', '—', 'A1/2', 'A2/2'])
  await button(page, 'Include').click()
  await button(page, 'Clear selection').click()
  await slide(page, 8).check()
  await button(page, 'Start appendix at slide 8').click()
  expect(await labels(page)).toEqual(['1/5', '2/5', '2/5', '—', '3/5', '4/5', '5/5', 'A1/1'])
  await button(page, 'Clear appendix').click()
  expect(await labels(page)).toEqual(['1/6', '2/6', '2/6', '—', '3/6', '4/6', '5/6', '6/6'])
  await page.getByLabel('Appendix starts at').selectOption('262')
  expect(await labels(page)).toEqual(example)
  await button(page, 'Help').click()
  await expect(page.getByRole('dialog')).toBeVisible()
  await button(page, 'Got it').click()
  await button(page, 'PowerPoint add-in').click()
  await expect(page.getByRole('link', { name: 'Download ZIP' })).toHaveAttribute(
    'href',
    /\/SlideCount-Addin\.zip$/,
  )
})
test('edits and reopens an ordinary untagged deck, removes only its numbers', async ({ page }) => {
  const deck = new pptxgen()
  for (let i = 1; i <= 20; i++) {
    const item = deck.addSlide()
    item.addText('研究 ' + i, { x: 1, y: 1, w: 5, h: 1 })
    item.addText('Existing 7/10', {
      x: 2,
      y: 4,
      w: 2,
      h: 0.4,
      objectName: 'SlideCount page number',
    })
    item.addNotes('speaker note ' + i)
  }
  const bytes = (await deck.write({ outputType: 'nodebuffer' })) as Buffer
  const original = unzipSync(bytes)
  const sent: string[] = []
  await page.goto('/')
  page.on('request', (req) => {
    if (/^https?:/.test(req.url())) sent.push(req.url())
  })
  await input(page).setInputFiles({
    name: 'Research.pptx',
    mimeType: 'application/octet-stream',
    buffer: bytes,
  })
  await expect(page.locator('[data-slide="1"] .slide-name')).toHaveText('研究 1')
  await expect(page.locator('.preview-title')).toHaveText('研究 1')
  await slide(page, 3).check()
  await slide(page, 5).click({ modifiers: ['Shift'] })
  await button(page, 'Group').click()
  await page.getByLabel('Appendix starts at').selectOption({ label: 'Slide 16' })
  const values = await labels(page)
  expect(values.slice(2, 6)).toEqual(['3/13', '3/13', '3/13', '4/13'])
  expect(values.slice(-6)).toEqual(['13/13', 'A1/5', 'A2/5', 'A3/5', 'A4/5', 'A5/5'])
  await button(page, 'Top center').click()
  await button(page, 'Indigo').click()
  await button(page, 'Bold').click()
  await page.getByLabel('Size', { exact: true }).fill('26')
  await page.getByLabel('Margin', { exact: true }).fill('34')
  const copy = await save(page)
  const xml = unzipSync(copy.buffer)
  const shape = strFromU8(xml['ppt/slides/slide3.xml']!)
  expect(shape).toContain('>3/13<')
  expect(shape).toContain('>Existing 7/10<')
  expect(shape).toContain('sz="2600"')
  expect(shape).toContain('algn="ctr"')
  expect(shape).toContain('val="4F46B9"')
  expect(shape).toContain('y="431800"')
  expect(xml['ppt/notesSlides/notesSlide3.xml']).toEqual(
    original['ppt/notesSlides/notesSlide3.xml'],
  )
  await input(page).setInputFiles(copy)
  await expect(page.locator('h1')).toHaveText(copy.name)
  await expect(button(page, 'Top center')).toHaveAttribute('aria-pressed', 'true')
  expect(await labels(page)).toEqual(values)
  const twice = await save(page)
  expect(twice.name).toEqual(copy.name)
  expect(strFromU8(unzipSync(twice.buffer)['ppt/slides/slide3.xml']!).split('>3/13<')).toHaveLength(
    2,
  )
  await button(page, 'Remove numbers').click()
  const removed = await save(page, 'Save without numbers')
  const changed = strFromU8(unzipSync(removed.buffer)['ppt/slides/slide3.xml']!)
  expect(changed).not.toContain('>3/13<')
  expect(changed).toContain('>Existing 7/10<')
  await input(page).setInputFiles(removed)
  await expect(page.locator('h1')).toHaveText(removed.name)
  await expect(button(page, 'Remove numbers')).toHaveCount(0)
  expect(await labels(page)).toEqual(values)
  expect(sent).toEqual([])
})
test('rejects damaged and unsupported uploads without losing the open file', async ({ page }) => {
  await page.goto('/')
  const payload = { mimeType: 'application/octet-stream', buffer: Buffer.from('damaged') }
  await input(page).setInputFiles({ ...payload, name: 'bad.pptx' })
  await expect(page.getByRole('alert')).toContainText('Could not read')
  expect(await labels(page)).toEqual(example)
  await button(page, 'Dismiss error').click()
  await input(page).setInputFiles({ ...payload, name: 'bad.pptm' })
  await expect(page.getByRole('alert')).toContainText('.pptx')
  expect(await labels(page)).toEqual(example)
})
test('small windows keep the list and settings usable', async ({ page }) => {
  await page.goto('/')
  for (const width of [280, 320, 375, 420, 560, 820, 841, 940, 1200]) {
    await page.setViewportSize({ width, height: 720 })
    if (width <= 840) {
      await button(page, 'Settings').click()
      await expect(page.getByLabel('Appendix starts at')).toBeVisible()
      expect(await page.evaluate(() => document.body.scrollWidth)).toBeLessThanOrEqual(width)
      await button(page, 'Slides').click()
    }
    await expect(slide(page, 2)).toBeVisible()
    expect(await page.evaluate(() => document.body.scrollWidth)).toBeLessThanOrEqual(width)
  }
})
