import './setup'
import { it, expect, beforeAll } from 'vitest'
import { readFileSync, writeFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import pptxgen from 'pptxgenjs'
import { inspect, openFile, saveCopy, officeSnapshot, type Presentation } from '../src/pptx/deck'
import { changeRules, footerName, optionsKey } from '../src/model'
let file: Presentation
beforeAll(async () => {
  const deck = new pptxgen()
  for (let i = 1; i <= 8; i++) {
    const s = deck.addSlide()
    s.addText('Heading ' + i, { x: 1, y: 1, w: 7, h: 1 })
    s.addText('7/10', { x: 3, y: 4, w: 2, h: 1, objectName: footerName })
    s.addNotes('Keep speaker notes.')
  }
  const parts = unzipSync((await deck.write({ outputType: 'uint8array' })) as Uint8Array)
  for (const [i, flag] of [
    [2, '0'],
    [4, 'false'],
  ]) {
    const part = 'ppt/slides/slide' + i + '.xml'
    parts[part] = strToU8(strFromU8(parts[part]!).replace('<p:sld ', '<p:sld show="' + flag + '" '))
  }
  file = openFile(zipSync(parts), 'real.pptx')
})
const texts = (f: Presentation) => f.deck.slides.map((s) => s.footers.map((t) => t.text).join(','))
it('adds editable text, excludes hidden pages, persists groups and separate appendix totals', () => {
  const draft = changeRules(
    file.deck,
    file.deck.slides.slice(1, 5).map((s) => s.id),
    'group',
  )
  draft.settings = { ...draft.settings, appendix: draft.slides[6]!.id }
  const saved = saveCopy(file, draft)
  const reopened = openFile(saved.bytes, 'result.pptx')
  expect(texts(reopened)).toEqual(['1/3', '', '2/3', '', '2/3', '3/3', 'A1/2', 'A2/2'])
  expect(optionsKey(reopened.deck)).toBe(optionsKey({ ...draft, enabled: true }))
  expect(officeSnapshot(saved.bytes)).toEqual(reopened.deck)
  expect(texts(file)).toEqual(Array(8).fill(''))
  for (let i = 1; i <= 8; i++) {
    const note = 'ppt/notesSlides/notesSlide' + i + '.xml'
    expect(reopened.files[note]).toEqual(file.files[note])
  }
})
it('uses stable IDs on update, preserves unrelated shapes and removes owned numbers only', () => {
  const first = saveCopy(file, file.deck).file
  const second = saveCopy(first, {
    ...first.deck,
    settings: { ...first.deck.settings, anchor: 'TC', size: 22 },
  }).file
  expect(texts(first)).toEqual(texts(second))
  expect(first.deck.slides.map((s) => s.footers)).toEqual(second.deck.slides.map((s) => s.footers))
  expect(Object.keys(first.files).sort()).toEqual(Object.keys(second.files).sort())
  const removed = saveCopy(second, second.deck, false).file
  expect(texts(removed)).toEqual(Array(8).fill(''))
  for (const s of removed.deck.slides) expect(strFromU8(removed.files[s.path]!)).toContain('7/10')
  expect(Object.keys(removed.files).filter((n) => n.startsWith('ppt/tags/'))).toHaveLength(1)
})
it('reads presentation order and custom 4:3 geometry independently from filenames', () => {
  const parts = { ...file.files },
    p = 'ppt/presentation.xml'
  parts[p] = strToU8(
    strFromU8(parts[p]!)
      .replace(/(<p:sldId [^>]+\/>)(<p:sldId [^>]+\/>)/, '$2$1')
      .replace(/<p:sldSz [^>]+\/>/, '<p:sldSz cx="9144000" cy="6858000"/>'),
  )
  const notes = inspect(parts)
  expect(notes.slides[0]!.hidden).toBe(true)
  expect(notes.slides.map((s) => s.title).slice(0, 2)).toEqual(['Heading 2', 'Heading 1'])
  expect([notes.width, notes.height]).toEqual([720, 540])
})
it('rejects external references, damaged archives and macros', () => {
  expect(() => openFile(new Uint8Array([0, 1]), 'bad.pptx')).toThrow()
  const p = 'ppt/_rels/presentation.xml.rels'
  const invalid = {
    ...file.files,
    [p]: strToU8(
      strFromU8(file.files[p]!).replace(
        /Target="slides\//,
        'TargetMode="External" Target="slides/',
      ),
    ),
  }
  expect(() => inspect(invalid)).toThrow()
  expect(() =>
    openFile(zipSync({ ...file.files, 'ppt/vbaProject.bin': new Uint8Array(1) }), 'test.pptx'),
  ).toThrow()
})
if (process.env.TEST_DECK && process.env.TEST_OUT)
  it('round trips a supplied interoperability fixture', () => {
    const orig = openFile(readFileSync(process.env.TEST_DECK!), 'copy.pptx')
    const draft = changeRules(
      orig.deck,
      orig.deck.slides.slice(0, 2).map((s) => s.id),
      'group',
    )
    draft.settings = { ...draft.settings, appendix: draft.slides[2]!.id }
    const saved = saveCopy(orig, draft)
    expect(texts(saved.file)).toEqual(['1/1', '1/1', 'A1/1'])
    for (const n of Object.keys(orig.files).filter(
      (n) => n.startsWith('ppt/media/') || n.startsWith('ppt/tags/'),
    ))
      expect(saved.file.files[n]).toEqual(orig.files[n])
    writeFileSync(process.env.TEST_OUT!, saved.bytes)
    writeFileSync(
      process.env.TEST_OUT!.replace('.pptx', '-removed.pptx'),
      saveCopy(saved.file, saved.file.deck, false).bytes,
    )
  })
const sampleParts = () => unzipSync(readFileSync('public/SlideCount-Example.pptx'))
it('keeps other add-ins’ metadata when copied slides share a rule part', () => {
  const files = sampleParts()
  const third = 'ppt/slides/_rels/slide3.xml.rels'
  files[third] = strToU8(strFromU8(files[third]!).replace('tags/tag5.xml', 'tags/tag3.xml'))
  const shared = 'ppt/tags/tag3.xml'
  files[shared] = strToU8(
    strFromU8(files[shared]!).replace(
      '</p:tagLst>',
      '<p:tag name="OTHER_APP" val="preserveMe"/></p:tagLst>',
    ),
  )
  const original = openFile(zipSync(files), 'shared.pptx')
  const modified = changeRules(original.deck, [original.deck.slides[1]!.id], 'exclude')
  const result = saveCopy(original, modified).file
  expect(result.deck.slides[1]!.excluded).toBe(true)
  expect(result.deck.slides[2]!.excluded).toBe(false)
  expect(result.files[shared]).toEqual(files[shared])
  expect(
    Object.entries(result.files).filter(
      ([path, data]) => path.startsWith('ppt/tags/') && strFromU8(data).includes('preserveMe'),
    ),
  ).toHaveLength(2)
  expect(texts(result)).toEqual(['1/4', '', '2/4', '', '3/4', '4/4', 'A1/2', 'A2/2'])
})
it('keeps the boundary attached to its slide after reordering and refuses to guess after deletion', () => {
  const files = sampleParts()
  const path = 'ppt/presentation.xml'
  const original = strFromU8(files[path]!)
  files[path] = strToU8(
    original.replace(/(<p:sldId id="261"[^>]+\/>)(<p:sldId id="262"[^>]+\/>)/, '$2$1'),
  )
  const moved = openFile(zipSync(files), 'moved.pptx')
  expect(texts(saveCopy(moved, moved.deck).file)).toEqual([
    '1/3',
    '2/3',
    '2/3',
    '',
    '3/3',
    'A1/3',
    'A2/3',
    'A3/3',
  ])
  files[path] = strToU8(original.replace(/<p:sldId id="262"[^>]+\/>/, ''))
  const removed = openFile(zipSync(files), 'removed.pptx')
  expect(() => saveCopy(removed, removed.deck)).toThrow('appendix start was deleted')
  const resolved = { ...removed.deck, settings: { ...removed.deck.settings, appendix: null } }
  expect(texts(saveCopy(removed, resolved).file)).toEqual([
    '1/5',
    '2/5',
    '2/5',
    '',
    '3/5',
    '4/5',
    '5/5',
  ])
})
it('rejects ambiguous ownership and signed files without altering the input', () => {
  const files = sampleParts()
  const path = 'ppt/tags/tag2.xml'
  const before = files[path]!
  files[path] = strToU8(
    strFromU8(before).replace(
      '</p:tagLst>',
      '<p:tag name="slidecount_footer" val="V1"/></p:tagLst>',
    ),
  )
  expect(() => openFile(zipSync(files), 'duplicate.pptx')).toThrow('ambiguous tag data')
  files[path] = before
  files['_xmlsignatures/sig1.xml'] = strToU8('<Signature/>')
  expect(() => openFile(zipSync(files), 'signed.pptx')).toThrow('unsigned')
  expect(() => officeSnapshot(zipSync(files))).toThrow('unsigned')
  expect(files[path]).toEqual(before)
})
