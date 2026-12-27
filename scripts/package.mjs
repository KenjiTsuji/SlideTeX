import { readFile, writeFile, copyFile, mkdir } from 'node:fs/promises'
import { strToU8, zipSync } from 'fflate'

const manifest = await readFile('dist/manifest.xml', 'utf8')
const pane = manifest.match(/<SourceLocation DefaultValue="([^"]+)"/)?.[1]
// The address is displayed verbatim by two shells. Limit it to literal URL
// characters for packaging. Custom deployments can still use their XML alone.
if (!pane?.match(/^https:\/\/[A-Za-z0-9./:_-]+\/taskpane\.html$/)) {
  throw new Error('Use an HTTPS URL with a plain ASCII path for installer packages.')
}
const files = {
  'SlideTeX/SlideTeX.xml': strToU8(manifest),
  'SlideTeX/SlideTeX.html': await readFile('dist/index.html'),
  'SlideTeX/SlideTeX-Example.pptx': await readFile('dist/SlideTeX-Example.pptx'),
  'SlideTeX/LICENSE.txt': await readFile('dist/LICENSE.txt'),
  'SlideTeX/THIRD-PARTY.txt': await readFile('dist/THIRD-PARTY.txt'),
}
for (const name of [
  'Install-Windows.cmd',
  'Uninstall-Windows.cmd',
  'Install-Mac.command',
  'Uninstall-Mac.command',
  'README.txt',
]) {
  const source = (await readFile('install/' + name, 'utf8')).replaceAll('@PANE_URL@', pane)
  const executable = name.endsWith('.command')
  const bytes = strToU8(name.endsWith('.cmd') ? source.replace(/\r?\n/g, '\r\n') : source)
  files['SlideTeX/' + name] = [bytes, { os: 3, attrs: (executable ? 0o100755 : 0o100644) << 16 }]
}
await mkdir('release', { recursive: true })
const installer = zipSync(files, { level: 9, mtime: new Date(2026, 0, 1) })
await Promise.all([
  writeFile('release/SlideTeX-Addin.zip', installer),
  writeFile('dist/SlideTeX-Addin.zip', installer),
  copyFile('dist/index.html', 'release/SlideTeX.html'),
  copyFile('dist/manifest.xml', 'release/SlideTeX.xml'),
  copyFile('dist/SlideTeX-Example.pptx', 'release/SlideTeX-Example.pptx'),
])
console.log('Prepared standalone HTML and add-in files under release/')
