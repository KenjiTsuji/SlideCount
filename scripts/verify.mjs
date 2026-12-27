import assert from 'node:assert/strict'
import { readFile, stat } from 'node:fs/promises'
import { unzipSync, strFromU8 } from 'fflate'
import sharp from 'sharp'
import { DOMParser } from '@xmldom/xmldom'

const get = (name) => readFile('dist/' + name)
const content = (name) => readFile('dist/' + name, 'utf8')
const manifest = await content('manifest.xml')
const dom = new DOMParser().parseFromString(manifest, 'application/xml')
const els = (name) => Array.from(dom.getElementsByTagNameNS('*', name))
const guid = els('Id')[0].textContent
assert.match(guid, /^[0-9a-f-]{36}$/)
assert.equal(els('Permissions')[0].textContent, 'ReadWriteDocument')
assert.equal(els('OfficeTab')[0].getAttribute('id'), 'TabHome')
assert.equal(els('Host')[0].getAttribute('Name'), 'Presentation')
assert.equal(els('Action')[0].getAttribute('xsi:type'), 'ShowTaskpane')
assert.equal(els('Set')[0].getAttribute('Name'), 'PowerPointApi')
const resources = new Set(
  els('Resources').flatMap((el) =>
    Array.from(el.getElementsByTagName('*'), (v) => v.getAttribute('id')).filter(Boolean),
  ),
)
for (const node of els('*')) {
  const id = node.getAttribute('resid')
  if (id) assert(resources.has(id), 'Unresolved resource ' + id)
}
const url = new URL(els('SourceLocation')[0].getAttribute('DefaultValue'))
const base = new URL('./', url).href
assert.equal(url.protocol, 'https:')
assert.equal(url.href, base + 'taskpane.html')
for (const el of [
  ...els('Url'),
  ...els('Image'),
  ...els('IconUrl'),
  ...els('HighResolutionIconUrl'),
]) {
  const href = el.getAttribute('DefaultValue')
  if (!href) continue
  assert(href.startsWith(base))
  assert((await stat('dist/' + href.slice(base.length))).size > 0)
}
for (const px of [16, 32, 64, 80]) {
  const info = await sharp(await get('icon-' + px + '.png')).metadata()
  assert.equal(info.format, 'png')
  assert.equal(info.width, px)
  assert.equal(info.height, px)
}
const app = await content('index.html')
const pane = await content('taskpane.html')
const commands = await content('commands.html')
const src = 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js'
assert(!/<script [^>]*src=|<link [^>]*href="(?!data:)|<meta name="slidecount-host"/.test(app))
assert(app.includes('id="slidecount-license"') && app.includes('id="third-party-licenses"'))
assert(pane.includes('<meta name="slidecount-host"'))
assert(app.includes(base))
for (const html of [commands, pane]) {
  const sources = Array.from(html.matchAll(/<script [^>]*src="([^"]+)"/g), (m) => m[1])
  assert.deepEqual(sources, [src])
}
const archive = await get('SlideCount-Addin.zip')
assert(archive.equals(await readFile('release/SlideCount-Addin.zip')))
const contents = unzipSync(archive)
const item = (name) => contents['SlideCount/' + name]
for (const [source, name] of [
  ['index.html', 'SlideCount.html'],
  ['manifest.xml', 'SlideCount.xml'],
  ['SlideCount-Example.pptx', 'SlideCount-Example.pptx'],
  ['LICENSE.txt', 'LICENSE.txt'],
  ['THIRD-PARTY.txt', 'THIRD-PARTY.txt'],
]) {
  assert((await get(source)).equals(item(name)), 'Wrong packaged ' + name)
}
for (const name of [
  'Install-Windows.cmd',
  'Uninstall-Windows.cmd',
  'Install-Mac.command',
  'Uninstall-Mac.command',
  'README.txt',
]) {
  const text = strFromU8(item(name))
  assert(!text.includes('@PANE_URL@'))
  if (name !== 'README.txt') assert(text.includes(guid))
  if (!name.startsWith('Uninstall')) assert(text.includes(url.href))
  if (name.endsWith('.cmd')) assert.doesNotMatch(text, /(?<!\r)\n/)
  if (name.endsWith('.command')) assert(text.startsWith('#!/bin/sh\n'))
}
const sample = unzipSync(item('SlideCount-Example.pptx'))
const expected = ['1/4', '2/4', '2/4', '', '3/4', '4/4', 'A1/2', 'A2/2']
for (const [i, value] of expected.entries()) {
  const xml = strFromU8(sample['ppt/slides/slide' + (i + 1) + '.xml'])
  if (value) assert(xml.includes('>' + value + '<'))
  else assert(/<p:sld [^>]*show="0"/.test(xml) && !xml.includes('SlideCount page number'))
}
console.log(
  'Checked manifest, icons, local editor, Office.js, installers and all 8 example slides.',
)
