import { readFileSync } from 'node:fs'
import { DOMParser } from '@xmldom/xmldom'
import { expect, it } from 'vitest'

const xml = readFileSync('office/manifest.xml', 'utf8')
const manifest = new DOMParser().parseFromString(xml, 'application/xml')
const id = manifest.getElementsByTagName('Id')[0]!.textContent!

it('targets PowerPoint and declares an Office-compatible manifest version', () => {
  expect(manifest.getElementsByTagName('Host')[0]!.getAttribute('Name')).toBe('Presentation')
  expect(manifest.getElementsByTagName('Version')[0]!.textContent).toMatch(/^[1-9]\d*(?:\.\d+){3}$/)
  expect(id).toMatch(/^[\da-f-]{36}$/)
  expect(xml).toContain('Name="PowerPointApi" MinVersion="1.5"')
})
it('resolves every resource and uses HTTPS for all add-in pages', () => {
  const ids = Array.from(xml.matchAll(/\bid="(.*?)"/g), (m) => m[1])
  for (const match of xml.matchAll(/\bresid="(.*?)"/g)) expect(ids).toContain(match[1])
  for (const match of xml.matchAll(/\bDefaultValue="(http.*?)"/g))
    expect(match[1]).toMatch(/^https:\/\//)
  expect(xml).toContain('xsi:type="ShowTaskpane"')
})
it('uses the same application ID for install and removal on both platforms', () => {
  for (const platform of ['Windows.cmd', 'Mac.command']) {
    for (const action of ['Install', 'Uninstall']) {
      const script = readFileSync(`install/${action}-${platform}`, 'utf8')
      expect(script).toContain(id)
      expect(script).toContain('SlideTeX.xml')
      if (platform === 'Windows.cmd') {
        expect(script).toContain('HKCU\\Software\\Microsoft\\Office\\16.0\\Wef\\Developer')
        expect(script).not.toMatch(/HKLM|Unrestricted|ExecutionPolicy/i)
      } else {
        expect(script).toContain('com.microsoft.Powerpoint/Data/Documents/wef')
        expect(script).not.toContain('sudo')
      }
    }
  }
})
