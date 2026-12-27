import { openFile } from '../pptx/deck'
import { fileLimit, sizeError } from '../pptx/parts'

declare const __EXAMPLE__: string
export const repository = 'https://github.com/KenjiTsuji/SlideCount'
export const hosted = 'https://kenjitsuji.github.io/SlideCount/'
export const filename = 'SlideCount-Example.pptx'
export function example() {
  const data = Uint8Array.from(atob(__EXAMPLE__), (c) => c.charCodeAt(0))
  return openFile(data, filename)
}
const slides = import.meta.glob<string>('../sample/slide-*.png', {
  eager: true,
  query: '?inline',
  import: 'default',
})
export const thumbnail = (index: number) => slides['../sample/slide-' + (index + 1) + '.png']
export async function readFile(file: File) {
  if (!/\.pptx$/i.test(file.name) || file.size > fileLimit) throw new Error(sizeError)
  return openFile(new Uint8Array(await file.arrayBuffer()), file.name)
}
export function download(data: Uint8Array, name: string, enabled: boolean) {
  const blob = new Blob([new Uint8Array(data)], {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  })
  const link = document.createElement('a')
  link.href = URL.createObjectURL(blob)
  const stem = name.replace(/\.pptx$/i, '').replace(/-SlideCount(?:-removed)?$/i, '')
  link.download = stem + (enabled ? '-SlideCount' : '-SlideCount-removed') + '.pptx'
  document.body.appendChild(link)
  link.click()
  link.remove()
  window.setTimeout(() => URL.revokeObjectURL(link.href), 30000)
  return link.download
}
