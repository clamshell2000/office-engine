// An OpenDocument file encrypted as a whole, as LibreOffice 24 and later save one with a password.
import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { writeZip } from '../src/core/zipwrite'

const MESSAGE = 'Password-protected OpenDocument files are not supported'
const manifest = (type: string) =>
  `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${type}"/><manifest:file-entry manifest:full-path="encrypted-package" manifest:media-type=""><manifest:encryption-data manifest:checksum-type="SHA256/1K" manifest:checksum="x"/></manifest:file-entry></manifest:manifest>`

const open = async (files: Record<string, string>, name: string) => new Engine(() => {}).open(new Blob([await writeZip(new Map(Object.entries(files)))]), { name })

describe('odf: a package encrypted as a whole (#1308)', () => {
  for (const [kind, name] of [
    ['text', 'a.odt'],
    ['spreadsheet', 'a.ods'],
    ['presentation', 'a.odp'],
    ['text-template', 'a.ott'],
    ['graphics', 'a.odg'],
  ]) {
    test(`${name} says it has a password`, async () => {
      const type = `application/vnd.oasis.opendocument.${kind}`
      await expect(open({ mimetype: type, 'encrypted-package': '\u0001garbled', 'META-INF/manifest.xml': manifest(type) }, name)).rejects.toThrow(MESSAGE)
    })
  }

  test('known by the manifest alone', async () => {
    await expect(open({ 'encrypted-package': 'x', 'META-INF/manifest.xml': manifest('application/vnd.oasis.opendocument.text') }, 'a.odt')).rejects.toThrow(MESSAGE)
  })

  test('another archive with such an entry is not called OpenDocument', async () => {
    await expect(open({ 'encrypted-package': 'x' }, 'a.zip')).rejects.not.toThrow(MESSAGE)
  })
})
