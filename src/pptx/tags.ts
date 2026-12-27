import type { Unzipped } from 'fflate'
import {
  child,
  element,
  nodes,
  ns,
  readXml,
  relationships,
  relPath,
  targetPath,
  writeXml,
  references,
} from './parts'

const invalid = 'The presentation has ambiguous tag data. No changes were made.'
const type = 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml'
const typesFile = '[Content_Types].xml'
export const presentation = 'ppt/presentation.xml'

export function part(files: Unzipped, path: string) {
  const doc = readXml(files, path)
  const rels = readXml(files, relPath(path))
  return { files, path, doc, rels, byId: relationships(rels) }
}
type Part = ReturnType<typeof part>

function lookup(part: Part, parent: Element) {
  const list = child(parent, ns.p, 'custDataLst')
  const link = child(list, ns.p, 'tags')
  if (!link || !list) return
  const id = link.getAttributeNS(ns.r, 'id') ?? ''
  const rel = part.byId.get(id)
  const path = targetPath(part.path, rel, 'tags')
  if (!rel || !path || !/^ppt\/tags\/[^/]+\.xml$/i.test(path)) throw new Error(invalid)
  const doc = readXml(part.files, path)
  if (doc.documentElement.localName !== 'tagLst' || doc.documentElement.namespaceURI !== ns.p)
    throw new Error(invalid)
  return { list, link, rel, path, doc }
}

function findTag(doc: Document, key: string) {
  const matches = nodes(doc, ns.p, 'tag').filter(
    (n) => n.getAttribute('name')?.toUpperCase() === key,
  )
  if (matches.length > 1) throw new Error(invalid)
  return matches[0]
}

export function tag(part: Part, parent: Element | undefined, key: string) {
  const existing = parent && lookup(part, parent)
  if (!existing) return
  const t = findTag(existing.doc, key)
  if (t) return t.getAttribute('val') ?? ''
}

function add(
  parent: Element,
  namespace: string,
  name: string,
  attrs: Record<string, string>,
  before?: Element,
) {
  const node = element(parent.ownerDocument!, namespace, name, attrs)
  return parent.insertBefore(node, before ?? null)
}

export function editTags(files: Unzipped) {
  const types = readXml(files, typesFile)
  const known = new Set(Object.keys(files).map((t) => t.toLowerCase()))
  const refs = references(files)
  let next = 1
  let typesChanged = false
  function reserve() {
    while (known.has('ppt/tags/tag' + next + '.xml')) next++
    const path = 'ppt/tags/tag' + next++ + '.xml'
    known.add(path)
    add(types.documentElement, ns.ct, 'Override', { PartName: '/' + path, ContentType: type })
    typesChanged = true
    return path
  }
  function forget(path: string) {
    if ((refs.get(path.toLowerCase()) ?? 0) > 1) {
      refs.set(path.toLowerCase(), refs.get(path.toLowerCase())! - 1)
      return
    }
    delete files[path]
    for (const node of nodes(types, ns.ct, 'Override')) {
      if (node.getAttribute('PartName') === '/' + path) node.parentNode!.removeChild(node)
    }
    typesChanged = true
  }
  function remove(part: Part, existing: NonNullable<ReturnType<typeof lookup>>) {
    const { list, link, rel, path } = existing
    list.removeChild(link)
    if (!Array.from(list.childNodes).some((node) => node.nodeType === 1))
      list.parentNode!.removeChild(list)
    rel.parentNode!.removeChild(rel)
    part.byId.delete(rel.getAttribute('Id')!)
    forget(path)
  }
  function assertUnique(part: Part, rel: Element) {
    // A shared part can be copied, but two links sharing a single rId
    // inside one slide need a repair in PowerPoint before editing.
    const links = nodes(part.doc, ns.p, 'tags').filter(
      (n) => n.getAttributeNS(ns.r, 'id') === rel.getAttribute('Id'),
    )
    if (links.length !== 1) throw new Error(invalid)
  }
  function write(part: Part, parent: Element, key: string, value: string | undefined) {
    const existing = lookup(part, parent)
    if (existing) {
      const { doc, rel } = existing
      const old = findTag(doc, key)
      if ((old?.getAttribute('val') ?? undefined) === value) return
      assertUnique(part, rel)
      if (old && !value) old.parentNode!.removeChild(old)
      if (value)
        (old ?? add(doc.documentElement, ns.p, 'p:tag', { name: key })).setAttribute('val', value)
      if (!nodes(doc, ns.p, 'tag').length) {
        remove(part, existing)
        return
      }
      let path = existing.path
      if ((refs.get(path.toLowerCase()) ?? 0) > 1) {
        forget(path)
        path = reserve()
        rel.setAttribute(
          'Target',
          part.path === presentation ? path.slice(4) : '../' + path.slice(4),
        )
      }
      writeXml(files, path, doc)
    } else if (value) {
      const path = reserve()
      let id = 'rIdSlideCount'
      for (let i = 1; part.byId.has(id); i++) id = 'rIdSlideCount' + i
      const rel = add(part.rels.documentElement, ns.rel, 'Relationship', {
        Id: id,
        Type: ns.r + '/tags',
        Target: part.path === presentation ? path.slice(4) : '../' + path.slice(4),
      })
      part.byId.set(id, rel)
      // CT_Presentation, CT_CommonSlideData and CT_ApplicationNonVisualDrawingProps
      // have different required ordering for the customer data element.
      const nextNodes =
        parent.localName === 'presentation'
          ? ['kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst']
          : ['controls', 'extLst']
      const before = nextNodes.map((n) => child(parent, ns.p, n)).find(Boolean)
      const list =
        child(parent, ns.p, 'custDataLst') ?? add(parent, ns.p, 'p:custDataLst', {}, before)
      const link = add(list, ns.p, 'p:tags', {})
      link.setAttributeNS(ns.r, 'r:id', id)
      const doc = parent.ownerDocument!.implementation.createDocument(ns.p, 'p:tagLst', null)
      add(doc.documentElement, ns.p, 'p:tag', { name: key, val: value })
      writeXml(files, path, doc)
    }
  }
  function dropShape(part: Part, parent: Element) {
    const existing = lookup(part, parent)
    if (!existing) return
    assertUnique(part, existing.rel)
    remove(part, existing)
  }
  function save(part: Part) {
    writeXml(files, part.path, part.doc)
    writeXml(files, relPath(part.path), part.rels)
  }
  function finish() {
    if (typesChanged) writeXml(files, typesFile, types)
  }
  return { write, dropShape, save, finish }
}
