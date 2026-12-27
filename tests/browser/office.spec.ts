import { test, expect, type Page } from '@playwright/test'
import { powerPoint } from './powerpoint'

const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true })
const initial = ['1/4', '2/4', '2/4', '', '3/4', '4/4', 'A1/2', 'A2/2']
const numbers = (page: Page) =>
  page.evaluate(() =>
    window.mock.data().slides.map((s) =>
      s.shapes
        .filter((b) => b.tags.some((t) => t.key === 'SLIDECOUNT_FOOTER'))
        .map((b) => b.text)
        .join(','),
    ),
  )
const stats = (page: Page) => page.evaluate(() => window.mock.stats())
async function setup(page: Page) {
  await powerPoint(page)
  await expect(button(page, 'Group')).toBeEnabled()
  await button(page, 'Group').click()
  await button(page, 'Settings').click()
  await page.getByLabel('Appendix starts at').selectOption('262')
  await expect(page.locator('.totals')).toContainText('4 main pages')
  await expect(page.locator('.totals')).toContainText('2 appendix pages')
}
async function commit(page: Page) {
  await button(page, 'Apply numbers').click()
  await expect(page.getByRole('status')).toContainText('numbers applied')
  await expect.poll(() => numbers(page)).toEqual(initial)
}
test('PowerPoint selections, groups, preview, writing, resizing and removal', async ({ page }) => {
  await setup(page)
  expect(await stats(page)).toMatchObject({ writes: 0, reads: 1, closed: 1 })
  await button(page, 'Top left').click()
  await page.getByLabel('Size', { exact: true }).fill('22')
  await page.getByLabel('Margin', { exact: true }).fill('27')
  await button(page, 'Indigo').click()
  await button(page, 'Bold').click()
  await commit(page)
  const saved = await page.evaluate(() => window.mock.data())
  expect(saved.slides[2]!.shapes[1]).toMatchObject({
    top: 27,
    left: 27,
    text: '2/4',
    style: { name: 'Arial', color: '#4F46B9', size: 22, bold: true },
    align: 'Left',
    line: false,
    filled: false,
  })
  await button(page, 'Bottom right').click()
  await button(page, 'Update numbers').click()
  await expect(button(page, 'Update numbers')).toBeEnabled()
  const updated = await page.evaluate(() => window.mock.data())
  expect(updated.slides.map((s) => s.shapes.map((b) => b.id))).toEqual(
    saved.slides.map((s) => s.shapes.map((b) => b.id)),
  )
  const box = updated.slides[2]!.shapes[1]!
  expect(box.top + box.height).toBe(540 - 27)
  expect(box.left + box.width).toBe(960 - 27)
  await button(page, 'Reload presentation').click()
  await expect(page.getByLabel('Appendix starts at')).toHaveValue('262')
  await expect(page.getByLabel('Size', { exact: true })).toHaveValue('22')
  await button(page, 'Remove numbers').click()
  await page.getByRole('dialog').getByRole('button', { name: 'Remove numbers' }).click()
  await expect(page.getByRole('status')).toContainText('numbers removed')
  expect(await numbers(page)).toEqual(Array(8).fill(''))
  const removed = await page.evaluate(() => window.mock.data())
  for (const s of removed.slides) {
    expect(s.shapes).toHaveLength(1)
    expect(s.shapes[0]!.text).toBe(s.title)
  }
  expect(removed.slides[1]!.tags).toEqual(saved.slides[1]!.tags)
  const end = await stats(page)
  expect(end.closed).toEqual(end.reads)
})

test('auto-update handles hide, add, move and deleted appendix boundary', async ({ page }) => {
  await page.clock.install()
  await setup(page)
  await commit(page)
  await button(page, 'Slides').click()
  await page.evaluate(() => {
    window.mock.hide('259', false)
    window.mock.add('Further reading')
    window.mock.move('261', 0)
  })
  await page.clock.fastForward(13000)
  await expect
    .poll(() => numbers(page))
    .toEqual(['1/5', '2/5', '3/5', '3/5', '4/5', '5/5', 'A1/3', 'A2/3', 'A3/3'])
  await expect(page.locator('.totals')).toContainText('9 slides')
  const before = await stats(page)
  await page.clock.fastForward(13000)
  await expect.poll(async () => (await stats(page)).closed).toBeGreaterThan(before.closed)
  expect((await stats(page)).writes).toBe(before.writes)
  await page.evaluate(() => window.mock.remove('262'))
  await page.clock.fastForward(13000)
  await expect(page.getByRole('alert')).toContainText('first appendix slide was deleted')
  await expect(button(page, 'Update numbers')).toBeDisabled()
  expect((await stats(page)).writes).toBe(before.writes)
  await button(page, 'clear the appendix').click()
  await button(page, 'Update numbers').click()
  await expect
    .poll(() => numbers(page))
    .toEqual(['1/7', '2/7', '3/7', '3/7', '4/7', '5/7', '6/7', '7/7'])
})

test('keeps user edits pending and stops a stale write before touching the deck', async ({
  page,
}) => {
  await page.clock.install()
  await setup(page)
  await commit(page)
  await page.getByRole('switch', { name: 'Skip first slide' }).click()
  await page.evaluate(() => window.mock.move('260', 1))
  const before = await stats(page)
  await page.clock.fastForward(14000)
  expect((await stats(page)).reads).toEqual(before.reads)
  await button(page, 'Update numbers').click()
  await expect(page.getByRole('alert')).toContainText('changed')
  expect((await stats(page)).writes).toEqual(before.writes)
  await button(page, 'Reload presentation').click()
  await page.getByRole('dialog').getByRole('button', { name: 'Reload' }).click()
  await expect
    .poll(() => numbers(page))
    .toEqual(['1/4', '2/4', '3/4', '3/4', '', '4/4', 'A1/2', 'A2/2'])
})
test('auto-update is optional and never runs in slide show view', async ({ page }) => {
  await page.clock.install()
  await setup(page)
  await commit(page)
  await page.evaluate(() => {
    window.mock.view('read')
    window.mock.hide('259', false)
  })
  await page.clock.fastForward(13000)
  await expect(page.locator('.totals')).toContainText('5 main pages')
  expect(await numbers(page)).toEqual(initial)
  await page.evaluate(() => window.mock.view('edit'))
  await page.getByRole('switch', { name: 'Update automatically' }).click()
  await button(page, 'Update numbers').click()
  await expect(page.locator('.pane-meta')).toContainText('Manual updates')
  await page.evaluate(() => window.mock.hide('259', true))
  const before = await stats(page)
  await page.clock.fastForward(25000)
  expect((await stats(page)).reads).toBe(before.reads)
  expect((await numbers(page))[3]).toBe('3/5')
})
test('follows selection events and can jump to a slide in the deck', async ({ page }) => {
  await powerPoint(page)
  await expect(button(page, 'Group')).toBeEnabled()
  await page.evaluate(() => window.mock.select(['260', '261', '262']))
  await expect(page.getByText('3 selected')).toBeVisible()
  await button(page, 'Exclude').click()
  await expect(page.locator('.totals')).toContainText('4 main pages')
  await button(page, 'Include').click()
  await page.getByRole('button', { name: /Go to slide 8/ }).click()
  await expect.poll(async () => (await stats(page)).selection).toEqual(['263'])
  await expect(page.getByText('1 selected')).toBeVisible()
  await button(page, 'Start appendix at slide 8').click()
  await expect(page.locator('[data-slide="8"] .num')).toHaveText('A1/1')
})
test('supports manual selection sync without change events', async ({ page }) => {
  await powerPoint(page, 'noEvents')
  await expect(button(page, 'Group')).toBeEnabled()
  await page.evaluate(() => window.mock.select(['256']))
  await button(page, 'Use selection').click()
  await expect(page.getByText('1 selected')).toBeVisible()
  await expect(button(page, 'Group')).toBeDisabled()
})
for (const mode of ['incompatible', 'badSlice', 'empty', 'readOnly'] as const) {
  test('fails safely on ' + mode, async ({ page }) => {
    await powerPoint(page, mode)
    if (mode === 'readOnly') await button(page, 'Apply numbers').click()
    await expect(page.getByRole('alert')).toBeVisible()
    const end = await stats(page)
    expect(end.writes).toBe(0)
    expect(end.reads).toBe(end.closed)
  })
}
test('checks slide identity once more inside the native batch', async ({ page }) => {
  await setup(page)
  await page.evaluate(() => window.mock.invalidateOnSync())
  await button(page, 'Apply numbers').click()
  await expect(page.getByRole('alert')).toContainText('changed')
  expect((await stats(page)).writes).toBe(0)
})
test('reports unverified host writes instead of showing success', async ({ page }) => {
  await setup(page)
  await page.evaluate(() => window.mock.failVerification())
  await button(page, 'Apply numbers').click()
  await expect(page.getByRole('alert')).toContainText('could not verify')
  await expect(page.locator('.pane-meta')).not.toContainText('Auto-update on')
  await expect(page.getByRole('status')).toHaveCount(0)
})
test('pending input during an automatic read takes precedence over that read', async ({ page }) => {
  await page.clock.install()
  await setup(page)
  await commit(page)
  const start = await stats(page)
  await page.evaluate(() => {
    window.mock.holdNextRead()
    window.mock.hide('259', false)
  })
  await page.clock.fastForward(13000)
  await expect.poll(async () => (await stats(page)).reads).toBe(start.reads + 1)
  await page.getByRole('switch', { name: 'Skip first slide' }).click()
  await page.evaluate(() => window.mock.releaseRead())
  await expect.poll(async () => (await stats(page)).closed).toBe(start.closed + 1)
  await expect(page.getByRole('switch', { name: 'Skip first slide' })).toBeChecked()
  await expect(page.locator('.pane-meta')).toContainText('Unapplied changes')
  expect((await stats(page)).writes).toBe(start.writes)
  expect(await numbers(page)).toEqual(initial)
})
test('a cached pre-sync file triggers verification again without duplicate writes', async ({
  page,
}) => {
  await setup(page)
  const before = await stats(page)
  await page.evaluate(() => window.mock.simulateCachedFile())
  await commit(page)
  const after = await stats(page)
  expect(after.reads - before.reads).toBe(3)
  expect(after.closed).toBe(after.reads)
  expect(await numbers(page)).toEqual(initial)
})
