import type { Page } from '@playwright/test'
import { strToU8, zipSync } from 'fflate'

type Tag = { key: string; value: string }
type Shape = {
  id: string
  name: string
  text: string
  tags: Tag[]
  left: number
  top: number
  width: number
  height: number
  style: Record<string, unknown>
  align: string
  line: boolean
  filled: boolean
}
type Slide = { id: string; title: string; hidden: boolean; tags: Tag[]; shapes: Shape[] }
type Fixture = { tags: Tag[]; slides: Slide[] }
type Mode = 'normal' | 'readOnly' | 'incompatible' | 'badSlice' | 'noEvents' | 'empty'
interface Control {
  data: () => Fixture
  stats: () => {
    reads: number
    closed: number
    writes: number
    handlers: number
    selection: string[]
  }
  select: (ids: string[]) => void
  hide: (id: string, value: boolean) => void
  add: (title: string) => void
  move: (id: string, index: number) => void
  remove: (id: string) => void
  holdNextRead: () => void
  releaseRead: () => void
  simulateCachedFile: () => void
  failVerification: () => void
  invalidateOnSync: () => void
  view: (view: string) => void
}
declare global {
  interface Window {
    mock: Control
    compress: (data: Fixture) => Promise<number[]>
  }
}

// A deliberately small independent OOXML fixture. Every snapshot is rebuilt
// from the current mock Office state, including the actual text, tags and IDs.
function compress(data: Fixture) {
  const p = 'http://schemas.openxmlformats.org/presentationml/2006/main'
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const decl = 'xmlns:p="' + p + '" xmlns:a="' + a + '" xmlns:r="' + r + '"'
  const escape = (s: string) =>
    s.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;')
  const files: Record<string, Uint8Array> = {}
  const put = (key: string, xml: string) => (files[key] = strToU8(xml))
  let seq = 0
  function tags(values: Tag[], rels: string[], base: string) {
    if (!values.length) return ''
    const i = ++seq
    put(
      'ppt/tags/t' + i + '.xml',
      '<p:tagLst ' +
        decl +
        '>' +
        values
          .map((t) => '<p:tag name="' + escape(t.key) + '" val="' + escape(t.value) + '"/>')
          .join('') +
        '</p:tagLst>',
    )
    rels.push(
      '<Relationship Id="t' +
        i +
        '" Type="' +
        r +
        '/tags" Target="' +
        base +
        'tags/t' +
        i +
        '.xml"/>',
    )
    return '<p:custDataLst><p:tags r:id="t' + i + '"/></p:custDataLst>'
  }
  const links = (items: string[]) =>
    '<Relationships xmlns="' + rel + '">' + items.join('') + '</Relationships>'
  const main: string[] = []
  const ids = data.slides.map((s, i) => {
    const name = 'slide' + (i + 1) + '.xml'
    const refs: string[] = []
    const shapes = s.shapes
      .map(
        (box) =>
          '<p:sp><p:nvSpPr><p:cNvPr id="' +
          box.id +
          '" name="' +
          escape(box.name) +
          '"/><p:cNvSpPr/><p:nvPr>' +
          tags(box.tags, refs, '../') +
          '</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:p><a:r><a:t>' +
          escape(box.text) +
          '</a:t></a:r></a:p></p:txBody></p:sp>',
      )
      .join('')
    put(
      'ppt/slides/' + name,
      '<p:sld ' +
        decl +
        ' show="' +
        (s.hidden ? '0' : '1') +
        '"><p:cSld name="' +
        escape(s.title) +
        '"><p:spTree>' +
        shapes +
        '</p:spTree>' +
        tags(s.tags, refs, '../') +
        '</p:cSld></p:sld>',
    )
    put('ppt/slides/_rels/' + name + '.rels', links(refs))
    main.push('<Relationship Id="s' + i + '" Type="' + r + '/slide" Target="slides/' + name + '"/>')
    return '<p:sldId id="' + s.id + '" r:id="s' + i + '"/>'
  })
  put(
    'ppt/presentation.xml',
    '<p:presentation ' +
      decl +
      '><p:sldIdLst>' +
      ids.join('') +
      '</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/>' +
      tags(data.tags, main, '') +
      '</p:presentation>',
  )
  put('ppt/_rels/presentation.xml.rels', links(main))
  put(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>',
  )
  return Array.from(zipSync(files))
}

function install(mode: Mode) {
  let reads = 0,
    closed = 0,
    writes = 0,
    selection = ['257', '258'],
    last = 255
  let drop = false,
    stale = false,
    view = 'edit'
  let gate: Promise<void> | undefined,
    release = () => {},
    cached: Fixture | undefined,
    delayedRead = -1
  const handlers = new Set<() => void>()
  const load = () => {}
  const values = () => {
    const entries = new Map<string, string>()
    return {
      load,
      add: (key: string, value: string) => {
        writes++
        if (!drop) entries.set(key.toUpperCase(), value.toUpperCase())
      },
      delete: (key: string) => {
        writes++
        entries.delete(key)
      },
      get items() {
        return Array.from(entries, ([key, value]) => ({ key, value }))
      },
    }
  }
  const tags = values()
  function slide(title: string, hidden = false) {
    const id = String(++last)
    let serial = 1
    const boxes: ReturnType<typeof create>[] = []
    function create(
      text: string,
      options: { width: number; height: number; left: number; top: number },
    ) {
      const shapeId = String(++serial)
      const fill = {
        filled: true,
        clear: () => {
          fill.filled = false
        },
      }
      return {
        ...options,
        id: shapeId,
        load,
        name: '',
        type: 'TextBox',
        tags: values(),
        fill,
        lineFormat: { visible: true },
        textFrame: {
          textRange: {
            text,
            load,
            font: {} as Record<string, unknown>,
            paragraphFormat: { horizontalAlignment: '', bulletFormat: { visible: true } },
          },
        },
        delete() {
          writes++
          boxes.splice(
            boxes.findIndex((box) => box.id === shapeId),
            1,
          )
        },
      }
    }
    const heading = create(title, { left: 20, top: 35, width: 370, height: 50 })
    heading.name = 'SlideCount page number'
    boxes.push(heading)
    return {
      id,
      hidden,
      title,
      tags: values(),
      shapes: {
        items: boxes,
        getItem: (id: string) => {
          const shape = boxes.find((b) => b.id === id)
          if (!shape) throw new Error('Missing shape')
          return shape
        },
        addTextBox: (...args: Parameters<typeof create>) => {
          writes++
          const box = create(...args)
          boxes.push(box)
          return box
        },
      },
    }
  }
  const slides = {
    load,
    items:
      mode === 'empty'
        ? []
        : [
            'Opening',
            'Method',
            'Method, continued',
            'Backup',
            'Results',
            'Discussion',
            'Appendix',
            'Data',
          ].map((title, i) => slide(title, i === 3)),
  }
  const data = (): Fixture => ({
    tags: tags.items,
    slides: slides.items.map((s) => ({
      id: s.id,
      title: s.title,
      hidden: s.hidden,
      tags: s.tags.items,
      shapes: s.shapes.items.map((b) => ({
        id: b.id,
        name: b.name,
        text: b.textFrame.textRange.text,
        style: b.textFrame.textRange.font,
        tags: b.tags.items,
        left: b.left,
        top: b.top,
        width: b.width,
        height: b.height,
        align: b.textFrame.textRange.paragraphFormat.horizontalAlignment,
        line: b.lineFormat.visible,
        filled: b.fill.filled,
      })),
    })),
  })
  const select = (ids: string[]) => {
    selection = ids
    handlers.forEach((h) => h())
  }
  const get = (id: string) => slides.items.find((s) => s.id === id)!
  const presentation = {
    tags,
    slides,
    getSelectedSlides: () => ({ load, items: selection.map(get).filter(Boolean) }),
    setSelectedSlides: select,
  }
  const run = async (task: (ctx: unknown) => Promise<unknown>) =>
    task({
      presentation,
      sync: async () => {
        if (stale) {
          stale = false
          slides.items.reverse()
        }
      },
    })
  window.mock = {
    data,
    stats: () => ({ reads, closed, writes, selection, handlers: handlers.size }),
    select,
    hide: (id, value) => {
      get(id).hidden = value
    },
    add: (title) => {
      slides.items.push(slide(title))
    },
    move: (id, index) => {
      const row = get(id)
      slides.items.splice(slides.items.indexOf(row), 1)
      slides.items.splice(index, 0, row)
    },
    remove: (id) => {
      slides.items.splice(slides.items.indexOf(get(id)), 1)
      selection = selection.filter((i) => i !== id)
    },
    holdNextRead: () => {
      gate = new Promise<void>((resolve) => {
        release = resolve
      })
    },
    releaseRead: () => release(),
    simulateCachedFile: () => {
      cached = data()
      delayedRead = reads + 2
    },
    failVerification: () => {
      drop = true
    },
    invalidateOnSync: () => {
      stale = true
    },
    view: (value) => {
      view = value
    },
  }
  type Callback = (result: { status: string; value?: unknown }) => void
  const ok = (cb: Callback, value?: unknown) => cb({ status: 'succeeded', value })
  const doc = {
    mode: mode === 'readOnly' ? 'readOnly' : 'readWrite',
    getActiveViewAsync: (cb: Callback) => ok(cb, view),
    addHandlerAsync(_event: string, fn: () => void, cb: Callback) {
      if (mode === 'noEvents') return cb({ status: 'failed' })
      handlers.add(fn)
      ok(cb)
    },
    removeHandlerAsync(_event: string, opt: { handler: () => void }, cb: Callback) {
      handlers.delete(opt.handler)
      ok(cb)
    },
    async getFileAsync(type: string, opts: { sliceSize: number }, cb: Callback) {
      if (type !== 'compressed' || opts.sliceSize > 4194304) return cb({ status: 'failed' })
      reads++
      const snapshot = reads === delayedRead && cached ? cached : data()
      if (gate) {
        const pending = gate
        gate = undefined
        await pending
      }
      const bytes = await window.compress(snapshot)
      const size = bytes.length,
        unit = 2048
      ok(cb, {
        size,
        sliceCount: Math.ceil(size / unit),
        getSliceAsync(index: number, cb: Callback) {
          const part = bytes.slice(index * unit, (index + 1) * unit)
          if (mode === 'badSlice' && index === 1) return cb({ status: 'failed' })
          ok(cb, { size: part.length, data: part, index })
        },
        closeAsync(cb: Callback) {
          closed++
          ok(cb)
        },
      })
    },
  }
  Object.assign(window, {
    Office: {
      onReady: async () => {
        Object.assign(window, { PowerPoint: { run } })
        return { host: 'PowerPoint' }
      },
      context: {
        document: doc,
        requirements: {
          isSetSupported: (api: string, ver: string) =>
            mode !== 'incompatible' && api === 'PowerPointApi' && ver === '1.5',
        },
      },
      HostType: { PowerPoint: 'PowerPoint' },
      AsyncResultStatus: { Succeeded: 'succeeded' },
      FileType: { Compressed: 'compressed' },
      EventType: { DocumentSelectionChanged: 'selection' },
      DocumentMode: { ReadOnly: 'readOnly' },
    },
  })
}

export async function powerPoint(page: Page, mode: Mode = 'normal', width = 366, height = 740) {
  await page.setViewportSize({ width, height })
  await page.route('https://appsforoffice.microsoft.com/**', (r) =>
    r.fulfill({ contentType: 'application/javascript', body: '/* mock Office.js */' }),
  )
  await page.exposeFunction('compress', compress)
  await page.addInitScript(install, mode)
  await page.goto('/taskpane.html')
}
