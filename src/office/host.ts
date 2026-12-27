import {
  configuration,
  decodeConfiguration,
  encodeRule,
  footerName,
  hasMissingBoundary,
  key,
  marker,
  matchesPlan,
  optionsKey,
  paginate,
  placement,
  snapshotKey,
  type Deck,
} from '../model'
import { officeSnapshot } from '../pptx/deck'
import { snapshotLimit } from '../pptx/parts'

const stale = 'The slides or numbering rules changed. Reload the presentation before applying.'
const unsupported =
  'SlideCount needs PowerPoint with PowerPointApi 1.5 and read access to the presentation. You can also open a .pptx in the browser editor.'
const notSaved =
  'PowerPoint could not verify every change. Reload and check the deck before saving.'
const cantRead =
  'PowerPoint could not read this presentation. Save a local .pptx and reload, or use the browser editor.'

export async function initialize() {
  if (!window.Office?.onReady) throw new Error(unsupported)
  let timer: number | undefined
  const timeout = new Promise<never>((_, reject) => {
    timer = window.setTimeout(
      () =>
        reject(new Error('PowerPoint did not respond. Reopen the pane and check your connection.')),
      15000,
    )
  })
  const result = await Promise.race([Office.onReady(), timeout]).finally(() =>
    window.clearTimeout(timer),
  )
  if (
    !window.PowerPoint ||
    result.host !== Office.HostType.PowerPoint ||
    !Office.context.requirements.isSetSupported('PowerPointApi', '1.5') ||
    !Office.context.document.getFileAsync
  )
    throw new Error(unsupported)
}

// CompressedFile is the cross-platform way to read p:sld/@show, which
// PowerPointApi 1.5 does not expose. Always release the file handle.
const readFile = () =>
  new Promise<Office.File>((resolve, reject) => {
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 4 * 1024 * 1024 },
      (r) => {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value)
        else reject(new Error(cantRead))
      },
    )
  })
const getSlice = (file: Office.File, index: number) =>
  new Promise<Office.Slice>((resolve, reject) => {
    file.getSliceAsync(index, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded
        ? resolve(r.value)
        : reject(new Error(cantRead)),
    )
  })
// Reading the compressed file is more expensive for media-heavy presentations.
// Slow down background reads on large files, including the wait after a manual edit.
let sizeMB = 0
export const pollDelay = () => (sizeMB >= 64 ? 60000 : sizeMB >= 16 ? 30000 : 12000)

export async function snapshot() {
  const file = await readFile()
  let bytes: Uint8Array
  try {
    if (
      !Number.isSafeInteger(file.size) ||
      file.size <= 0 ||
      file.size > snapshotLimit ||
      file.sliceCount < 1
    )
      throw new Error('Open a PowerPoint file up to 256 MB.')
    sizeMB = file.size / 1048576
    bytes = new Uint8Array(file.size)
    let offset = 0
    for (let i = 0; i < file.sliceCount; i++) {
      const s = await getSlice(file, i)
      const data = new Uint8Array(s.data)
      if (s.index !== i || s.size !== data.length || offset + s.size > bytes.length)
        throw new Error(cantRead)
      bytes.set(data, offset)
      offset += s.size
    }
    if (offset !== bytes.length) throw new Error(cantRead)
  } finally {
    await new Promise<void>((resolve) => file.closeAsync(() => resolve()))
  }
  return officeSnapshot(bytes)
}

export function selectedIds() {
  return PowerPoint.run(async (ctx) => {
    const selected = ctx.presentation.getSelectedSlides()
    selected.load('items/id')
    await ctx.sync()
    return selected.items.map((item) => item.id)
  })
}

export async function selectSlide(id: string) {
  return PowerPoint.run(async (ctx) => {
    ctx.presentation.setSelectedSlides([id])
    await ctx.sync()
  })
}

export function listenSelection(active: () => void) {
  const doc = Office.context.document
  const event = Office.EventType.DocumentSelectionChanged
  let registered = false,
    disposed = false
  const remove = () => {
    try {
      doc.removeHandlerAsync(event, { handler: active }, () => {})
    } catch {
      /* The document may already be closing. */
    }
  }
  try {
    doc.addHandlerAsync(event, active, (result) => {
      registered = result.status === Office.AsyncResultStatus.Succeeded
      if (disposed && registered) remove()
    })
  } catch {
    // Manual selection and checkboxes still work in hosts without this event.
  }
  return () => {
    disposed = true
    if (registered) remove()
  }
}

function read(tags: PowerPoint.TagCollection, name: string) {
  return tags.items.find((t) => t.key.toUpperCase() === name)?.value.toUpperCase()
}

function style(shape: PowerPoint.Shape, deck: Deck, label: string) {
  const rect = placement(deck, label)
  shape.width = rect.width
  shape.height = rect.height
  shape.left = rect.left
  shape.top = rect.top
  shape.fill.clear()
  shape.lineFormat.visible = false
  const frame = shape.textFrame
  frame.autoSizeSetting = 'AutoSizeNone'
  frame.wordWrap = false
  frame.verticalAlignment = 'Middle'
  frame.leftMargin = 0
  frame.rightMargin = 0
  frame.topMargin = 0
  frame.bottomMargin = 0
  const range = frame.textRange
  range.text = label
  range.font.name = 'Arial'
  range.font.size = rect.size
  range.font.bold = deck.settings.bold
  range.font.italic = false
  range.font.color = deck.settings.color
  range.paragraphFormat.horizontalAlignment = rect.align
  range.paragraphFormat.bulletFormat.visible = false
}

const inEditMode = (automatic = false) =>
  new Promise<boolean>((resolve) => {
    const doc = Office.context.document
    if (doc.mode === Office.DocumentMode?.ReadOnly && doc.mode !== undefined) return resolve(false)
    if (!doc.getActiveViewAsync) return resolve(true)
    doc.getActiveViewAsync((result) =>
      resolve(
        result.status === Office.AsyncResultStatus.Succeeded ? result.value === 'edit' : !automatic,
      ),
    )
  })

// Only tagged text boxes are ours. Verify identity and content in the
// live host after reading the compressed file, before queuing any writes.
async function write(current: Deck, desired: Deck, automatic: boolean) {
  const plan = paginate(desired)
  if (hasMissingBoundary(desired))
    throw new Error('The appendix start was deleted. Choose its new start or select None.')
  if (
    desired.slides.length !== current.slides.length ||
    current.slides.some((s, i) => s.id !== desired.slides[i]?.id)
  )
    throw new Error(stale)
  let changed = false
  try {
    await PowerPoint.run(async (ctx) => {
      const { slides, tags } = ctx.presentation
      slides.load('items/id')
      tags.load('items/key,items/value')
      await ctx.sync()
      if (
        slides.items.length !== current.slides.length ||
        slides.items.some((s, i) => s.id !== current.slides[i]!.id)
      )
        throw new Error(stale)
      const oldConfig = read(tags, key.configuration)
      const prior = decodeConfiguration(oldConfig)
      if (
        configuration(prior.settings, prior.enabled) !==
        configuration(current.settings, current.enabled)
      )
        throw new Error(stale)
      const rows = slides.items.map((slide, i) => {
        const old = current.slides[i]!
        slide.tags.load('items/key,items/value')
        const shapes = old.footers.map((f) => {
          const shape = slide.shapes.getItem(f.id)
          shape.load('id,type')
          shape.tags.load('items/key,items/value')
          shape.textFrame.textRange.load('text')
          return shape
        })
        return { slide, old, shapes, page: plan.pages[i]! }
      })
      await ctx.sync()
      for (const { slide, shapes, old } of rows) {
        if (read(slide.tags, key.rule) !== encodeRule(old)) throw new Error(stale)
        for (const [j, shape] of shapes.entries()) {
          const ref = old.footers[j]!
          if (
            !['TextBox', 'GeometricShape'].includes(shape.type) ||
            shape.id !== ref.id ||
            read(shape.tags, key.footer) !== marker ||
            shape.textFrame.textRange.text.trim() !== ref.text
          )
            throw new Error(stale)
        }
      }
      const config = configuration(desired.settings, desired.enabled)
      if (config !== oldConfig) tags.add(key.configuration, config)
      for (const { slide, shapes, page, old } of rows) {
        const value = encodeRule(page.slide)
        if (value !== encodeRule(old)) {
          if (value) slide.tags.add(key.rule, value)
          else slide.tags.delete(key.rule)
        }
        const label = desired.enabled ? page.label : ''
        if (label) {
          let shape = shapes[0]
          if (!shape) {
            const { width, height, left, top } = placement(desired, label)
            shape = slide.shapes.addTextBox(label, { width, height, left, top })
            shape.name = footerName
            shape.tags.add(key.footer, marker)
          }
          if (!automatic || !shapes[0] || old.footers[0]?.text !== label)
            style(shape, desired, label)
        }
        for (const extra of shapes.slice(label ? 1 : 0)) extra.delete()
      }
      changed = true
      await ctx.sync()
    })
  } catch (err) {
    if (changed) throw new Error(notSaved)
    if (err instanceof Error && err.message === stale) throw err
    throw new Error(
      'Cannot confirm the slide order and existing footer tags. Reload the presentation before applying.',
    )
  }
  let after = await snapshot()
  const verified = () => optionsKey(after) === optionsKey(desired) && matchesPlan(after)
  if (!verified() && snapshotKey(after) === snapshotKey(current)) {
    // Some hosts can return the last pre-sync file once. Re-read only. Never
    // replay an uncertain write, which could insert a second set of numbers.
    await new Promise((resolve) => window.setTimeout(resolve, 350))
    after = await snapshot()
  }
  if (!verified()) throw new Error(notSaved)
  return after
}

export async function apply(current: Deck, draft: Deck, enabled: boolean) {
  if (!(await inEditMode()))
    throw new Error('Return to editing view and make sure this file is writable.')
  const live = await snapshot()
  if (snapshotKey(live) !== snapshotKey(current)) throw new Error(stale)
  return write(live, { ...draft, enabled }, false)
}

export async function refresh(beginUpdate: () => boolean) {
  const live = await snapshot()
  if (
    !live.enabled ||
    !live.settings.auto ||
    hasMissingBoundary(live) ||
    matchesPlan(live) ||
    !(await inEditMode(true)) ||
    !beginUpdate()
  )
    return { deck: live, changed: false }
  return { deck: await write(live, live, true), changed: true }
}
