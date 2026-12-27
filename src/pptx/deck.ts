import type { Unzipped } from 'fflate'
import {
  configuration,
  decodeConfiguration,
  decodeRule,
  encodeRule,
  footerName,
  hasMissingBoundary,
  key,
  marker,
  matchesPlan,
  optionsKey,
  paginate,
  placement,
  type Deck,
  type Slide,
} from '../model'
import { child, element, nodes, ns, pack, targetPath, unpack } from './parts'
import { part, presentation, tag, editTags } from './tags'

const invalid =
  'This presentation has an unsupported slide structure. The original stays unchanged.'
const points = (el: Element | undefined, name: string) => Number(el?.getAttribute(name)) / 12700
const emu = (v: number) => String(Math.round(v * 12700))
type XmlPart = ReturnType<typeof part>
type TagWriter = ReturnType<typeof editTags>
export type Presentation = { deck: Deck; files: Unzipped; name: string }

function content(doc: Document) {
  const root = doc.documentElement
  const common = child(root, ns.p, 'cSld')
  const tree = child(common, ns.p, 'spTree')
  if (root.localName !== 'sld' || root.namespaceURI !== ns.p || !common || !tree)
    throw new Error(invalid)
  return { root, common, tree }
}
function shapeAttributes(shape: Element) {
  const nv = child(shape, ns.p, 'nvSpPr')
  return { meta: child(nv, ns.p, 'nvPr'), props: child(nv, ns.p, 'cNvPr') }
}
function readSlide(files: Unzipped, path: string, id: string, index: number): Slide {
  const page = part(files, path)
  const { root, common, tree } = content(page.doc)
  const raw = root.getAttribute('show') ?? 'true'
  if (!/^(?:1|true|on|0|false|off)$/i.test(raw)) throw new Error(invalid)
  const hidden = /^(?:0|false|off)$/i.test(raw)
  const footers: Slide['footers'] = []
  let title = '',
    first = '',
    nativeNumber = false
  for (const shape of nodes(tree, ns.p, 'sp')) {
    const { meta, props } = shapeAttributes(shape)
    const kind = child(meta, ns.p, 'ph')?.getAttribute('type')
    const text = nodes(shape, ns.a, 't')
      .map((n) => n.textContent)
      .join('')
      .trim()
    const stamp = tag(page, meta, key.footer)
    if (stamp !== undefined) {
      if (
        stamp.toUpperCase() !== marker ||
        !props?.getAttribute('id') ||
        !child(shape, ns.p, 'txBody')
      )
        throw new Error(invalid)
      if (shape.parentNode !== tree)
        throw new Error(
          'Ungroup the SlideCount number from other PowerPoint objects before updating.',
        )
      footers.push({ id: props.getAttribute('id')!, text })
      continue
    }
    if (
      kind === 'sldNum' ||
      nodes(shape, ns.a, 'fld').some((e) => e.getAttribute('type') === 'slidenum')
    )
      nativeNumber = true
    if (['sldNum', 'ftr', 'dt', 'hdr'].includes(kind ?? '')) continue
    if (!title && (kind === 'title' || kind === 'ctrTitle')) title = text
    first ||= text
  }
  const name = common.getAttribute('name')
  const rule = decodeRule(tag(page, common, key.rule))
  const heading = title || first || name || 'Slide ' + (index + 1)
  return {
    id,
    path,
    title: heading.replace(/\s+/g, ' ').slice(0, 160),
    hidden,
    footers,
    nativeNumber,
    ...rule,
  }
}

// Resolve actual presentation order. The order and numbers in slide*.xml
// filenames can be entirely different after a reorder in PowerPoint.
export function inspect(files: Unzipped): Deck {
  const pres = part(files, presentation)
  const root = pres.doc.documentElement
  const size = child(root, ns.p, 'sldSz')
  const width = points(size, 'cx'),
    height = points(size, 'cy')
  if (!(width >= 71.9 && height >= 71.9 && width <= 4032.1 && height <= 4032.1))
    throw new Error(invalid)
  const config = decodeConfiguration(tag(pres, root, key.configuration))
  const list = child(root, ns.p, 'sldIdLst')
  const ids = new Set<string>(),
    paths = new Set<string>()
  if (!list) throw new Error('Open a presentation with at least one slide.')
  const slides = nodes(list, ns.p, 'sldId').map((item, index) => {
    const id = item.getAttribute('id') ?? ''
    const rel = pres.byId.get(item.getAttributeNS(ns.r, 'id') ?? '')
    const path = targetPath(presentation, rel, 'slide')
    if (
      !/^\d{1,10}$/.test(id) ||
      !path ||
      !/^ppt\/slides\/[^/]+\.xml$/.test(path) ||
      ids.has(id) ||
      paths.has(path)
    )
      throw new Error(invalid)
    ids.add(id)
    paths.add(path)
    return readSlide(files, path, id, index)
  })
  if (!slides.length) throw new Error('Open a presentation with at least one slide.')
  return { slides, width, height, ...config }
}
export function openFile(bytes: Uint8Array, name: string): Presentation {
  const files = unpack(bytes)
  return { deck: inspect(files), files, name }
}
export function officeSnapshot(bytes: Uint8Array): Deck {
  return inspect(unpack(bytes, true))
}

function textBox(page: XmlPart, deck: Deck, text: string, id: string) {
  const make = (name: string, attrs: Record<string, string> = {}, ...children: Element[]) => {
    const node = element(page.doc, name.startsWith('p:') ? ns.p : ns.a, name, attrs)
    children.forEach((c) => node.appendChild(c))
    return node
  }
  const box = placement(deck, text)
  const { settings } = deck
  const run = make(
    'a:rPr',
    { lang: 'en-US', sz: String(box.size * 100), b: settings.bold ? '1' : '0', i: '0', u: 'none' },
    make('a:solidFill', {}, make('a:srgbClr', { val: settings.color.slice(1) })),
    make('a:latin', { typeface: 'Arial' }),
  )
  const value = make('a:t')
  value.textContent = text
  return make(
    'p:sp',
    {},
    make(
      'p:nvSpPr',
      {},
      make('p:cNvPr', { id, name: footerName }),
      make('p:cNvSpPr', { txBox: '1' }),
      make('p:nvPr'),
    ),
    make(
      'p:spPr',
      {},
      make(
        'a:xfrm',
        {},
        make('a:off', { x: emu(box.left), y: emu(box.top) }),
        make('a:ext', { cx: emu(box.width), cy: emu(box.height) }),
      ),
      make('a:prstGeom', { prst: 'rect' }, make('a:avLst')),
      make('a:noFill'),
      make('a:ln', {}, make('a:noFill')),
    ),
    make(
      'p:txBody',
      {},
      make(
        'a:bodyPr',
        { wrap: 'none', lIns: '0', rIns: '0', tIns: '0', bIns: '0', anchor: 'ctr' },
        make('a:noAutofit'),
      ),
      make('a:lstStyle'),
      make(
        'a:p',
        {},
        make(
          'a:pPr',
          {
            algn: box.align === 'Right' ? 'r' : box.align === 'Left' ? 'l' : 'ctr',
            marL: '0',
            indent: '0',
          },
          make('a:buNone'),
        ),
        make('a:r', {}, run, value),
      ),
    ),
  )
}

function updatePage(page: XmlPart, writer: TagWriter, deck: Deck, slide: Slide, label: string) {
  const { common, tree } = content(page.doc)
  writer.write(page, common, key.rule, encodeRule(slide))
  const managed = nodes(tree, ns.p, 'sp').filter(
    (sp) => tag(page, shapeAttributes(sp).meta, key.footer)?.toUpperCase() === marker,
  )
  let placed = false
  for (const shape of managed) {
    const { meta, props } = shapeAttributes(shape)
    if (shape.parentNode !== tree || !meta || !props) throw new Error(invalid)
    if (label && !placed) {
      // Retain identity, tags, links and stacking order. Overwrite just the
      // geometry and text of the one SlideCount-owned footer.
      const replacement = textBox(page, deck, label, props.getAttribute('id')!)
      for (const name of ['spPr', 'txBody']) {
        const original = child(shape, ns.p, name)
        if (!original) throw new Error(invalid)
        shape.replaceChild(child(replacement, ns.p, name)!, original)
      }
      placed = true
    } else {
      writer.dropShape(page, meta)
      tree.removeChild(shape)
    }
  }
  if (label && !placed) {
    const max = nodes(tree, ns.p, 'cNvPr').reduce(
      (max, e) => Math.max(max, Number(e.getAttribute('id'))),
      1,
    )
    if (!Number.isSafeInteger(max) || max >= 4294967295) throw new Error(invalid)
    const shape = textBox(page, deck, label, String(max + 1))
    tree.insertBefore(shape, child(tree, ns.p, 'extLst') ?? null)
    writer.write(page, shapeAttributes(shape).meta!, key.footer, marker)
  }
  writer.save(page)
}

export function saveCopy(file: Presentation, draft: Deck, enabled = true) {
  if (hasMissingBoundary(draft))
    throw new Error('The appendix start was deleted. Choose its new start or select None.')
  const deck = { ...draft, enabled }
  const files = { ...file.files }
  const writer = editTags(files)
  const pres = part(files, presentation)
  writer.write(
    pres,
    pres.doc.documentElement,
    key.configuration,
    configuration(deck.settings, enabled),
  )
  writer.save(pres)
  if (deck.slides.length !== file.deck.slides.length) throw new Error(invalid)
  for (const { slide, index, label } of paginate(deck).pages) {
    const old = file.deck.slides[index]!
    if (slide.path !== old.path || slide.id !== old.id) throw new Error(invalid)
    const text = enabled ? label : ''
    if (!text && !old.footers.length && encodeRule(old) === encodeRule(slide)) continue
    updatePage(part(files, slide.path), writer, deck, slide, text)
  }
  writer.finish()
  const checked = inspect(files)
  if (!matchesPlan(checked) || optionsKey(checked) !== optionsKey(deck))
    throw new Error('Could not verify the page numbers. The original stays unchanged.')
  return { bytes: pack(files), file: { name: file.name, deck: checked, files } }
}
