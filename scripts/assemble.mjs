import { readFile, writeFile } from 'node:fs/promises'
import sharp from 'sharp'

const defaultUrl = 'https://kenjitsuji.github.io/SlideCount/'
const base = new URL(process.env.SLIDECOUNT_URL || defaultUrl)
if (
  base.protocol !== 'https:' ||
  base.search ||
  base.hash ||
  base.username ||
  base.password ||
  !base.pathname.endsWith('/')
) {
  throw new Error('SLIDECOUNT_URL must be an HTTPS directory URL ending in /')
}
const office = '<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>'
const manifest = await readFile('office/manifest.xml', 'utf8')
const app = await readFile('dist/index.html', 'utf8')
const packages = [
  'react',
  'react-dom',
  'scheduler',
  'lucide-react',
  'fflate',
  '@fontsource-variable/inter',
]
const notices = await Promise.all(
  packages.map(async (name) => {
    const dir = 'node_modules/' + name
    const license = await readFile(dir + '/LICENSE', 'utf8')
    const { version } = JSON.parse(await readFile(dir + '/package.json', 'utf8'))
    return name + ' ' + version + '\n\n' + license
  }),
)
// Keep SlideCount's license separate from dependency notices, including offline.
const projectLicense = await readFile('LICENSE', 'utf8')
const licenses = notices.join('\n\n----------------------------------------\n\n')
const notice = (id, text) =>
  `<script type="text/plain" id="${id}">${text.replaceAll('</script', '<\\/script')}</script>`
const html = app
  .replaceAll(defaultUrl, () => base.href)
  .replace(
    '</body>',
    () =>
      notice('slidecount-license', projectLicense) +
      notice('third-party-licenses', licenses) +
      '</body>',
  )
const pane = html.replace(
  '<head>',
  '<head><meta name="slidecount-host" content="PowerPoint">' + office,
)
if (!pane.includes('name="slidecount-host"') || /<script [^>]*src=/.test(html))
  throw new Error('Check standalone and task pane script bundling')
await Promise.all([
  writeFile('dist/index.html', html),
  writeFile('dist/taskpane.html', pane),
  writeFile(
    'dist/commands.html',
    `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>SlideCount</title>${office}</head><body><script>Office.onReady()</script></body></html>`,
  ),
  writeFile(
    'dist/manifest.xml',
    manifest.replaceAll(defaultUrl, () => base.href.replaceAll('&', '&amp;')),
  ),
  writeFile('dist/LICENSE.txt', projectLicense),
  writeFile('dist/THIRD-PARTY.txt', licenses),
  writeFile('dist/.nojekyll', ''),
  ...[16, 32, 64, 80].map((size) =>
    sharp('office/mark.svg', { density: 288 })
      .resize(size, size)
      .png()
      .toFile(`dist/icon-${size}.png`),
  ),
])
console.log('PowerPoint add-in: ' + base.href + 'taskpane.html')
