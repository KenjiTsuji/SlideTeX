import { defineConfig } from 'vitest/config'
import react from '@vitejs/plugin-react'
import { viteSingleFile } from 'vite-plugin-singlefile'
import pptxgen from 'pptxgenjs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'

// Generate a clean one-slide presentation at build time. The browser never
// needs to load PptxGenJS, JSZip or a remote template.
async function blankSlide() {
  const deck = new pptxgen()
  deck.layout = 'LAYOUT_WIDE'
  deck.author = deck.company = deck.subject = deck.title = 'SlideTeX'
  deck.addSlide()
  const bytes = (await deck.write({ outputType: 'uint8array' })) as Uint8Array
  const parts = unzipSync(bytes)
  // ECMA-376 CT_Presentation places the notes master before the slide list.
  // PptxGenJS 4.0.1 emits these two lists in the opposite order.
  const presentation = 'ppt/presentation.xml'
  parts[presentation] = strToU8(
    strFromU8(parts[presentation]!).replace(
      /(<p:sldIdLst>[\s\S]+?<\/p:sldIdLst>)\s*(<p:notesMasterIdLst>[\s\S]+?<\/p:notesMasterIdLst>)/,
      '$2$1',
    ),
  )
  const core = 'docProps/core.xml'
  parts[core] = strToU8(
    strFromU8(parts[core]!).replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ/g, '2026-01-01T00:00:00Z'),
  )
  return Buffer.from(zipSync(parts, { mtime: new Date(2026, 0, 1) })).toString('base64')
}

export default defineConfig(async () => ({
  plugins: [react(), viteSingleFile()],
  base: './',
  define: { __SLIDE_TEMPLATE__: JSON.stringify(await blankSlide()) },
  build: { target: 'es2020', reportCompressedSize: true, chunkSizeWarningLimit: 5000 },
  test: { include: ['tests/**/*.test.ts'], environment: 'node' },
}))
