import { readFile, writeFile } from 'node:fs/promises'
import sharp from 'sharp'

const defaultUrl = 'https://kenjitsuji.github.io/SlideTeX/'
const base = new URL(process.env.SLIDETEX_URL || defaultUrl)
if (
  base.protocol !== 'https:' ||
  base.search ||
  base.hash ||
  base.username ||
  base.password ||
  !base.pathname.endsWith('/')
) {
  throw new Error('SLIDETEX_URL must be an HTTPS directory URL ending in /')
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
  '@fontsource-variable/jetbrains-mono',
  '@codemirror/autocomplete',
  '@codemirror/view',
  '@codemirror/state',
  '@codemirror/commands',
  '@codemirror/language',
  '@codemirror/streamparser',
  '@lezer/lr',
  '@lezer/highlight',
  '@lezer/common',
  '@marijn/find-cluster-break',
  'crelt',
  'style-mod',
  'w3c-keyname',
  'pptxgenjs',
  '@mathjax/src',
  'mhchemparser',
]
const notices = await Promise.all(
  packages.map(async (name) => {
    const dir = 'node_modules/' + name
    const path = name === 'mhchemparser' ? 'LICENSE.txt' : 'LICENSE'
    const license = await readFile(dir + '/' + path, 'utf8')
    const { version } = JSON.parse(await readFile(dir + '/package.json', 'utf8'))
    const title =
      name === '@mathjax/src'
        ? 'MathJax including @mathjax/mathjax-tex-font and @mathjax/mathjax-newcm-font'
        : name
    return title + ' ' + version + '\n\n' + license
  }),
)
// Each distributable contains its font and library notices, even when a user
// only downloads the standalone HTML file.
const licenses = notices.join('\n\n----------------------------------------\n\n')
const html = app
  .replaceAll(defaultUrl, () => base.href)
  .replace(
    '</body>',
    () =>
      '<script type="text/plain" id="third-party-licenses">' +
      licenses.replaceAll('</script', '<\\/script') +
      '</script></body>',
  )
const pane = html.replace(
  '<head>',
  '<head><meta name="slidetex-host" content="PowerPoint">' + office,
)
if (!pane.includes('name="slidetex-host"') || /<script [^>]*src=/.test(html))
  throw new Error('Check standalone and task pane script bundling')
await Promise.all([
  writeFile('dist/index.html', html),
  writeFile('dist/taskpane.html', pane),
  writeFile(
    'dist/commands.html',
    `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>SlideTeX</title>${office}</head><body><script>Office.onReady()</script></body></html>`,
  ),
  writeFile(
    'dist/manifest.xml',
    manifest.replaceAll(defaultUrl, () => base.href.replaceAll('&', '&amp;')),
  ),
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
