/** OpenDocument (ODF 1.0-1.3) text, spreadsheet and presentation files → DOCX, XLSX, PPTX. */
import type { ZipArchive } from '../../zip'
import { OdfPackage } from './common'
import { odpToPptx } from './odp'
import { odsToXlsx } from './ods'
import { odtToDocx } from './odt'
import { OdtRecord } from './odt-record'
import { dict } from '../../dict'

export type OdfFormat = 'odt' | 'ods' | 'odp'

const MIMETYPE = /^application\/vnd\.oasis\.opendocument\.(text|spreadsheet|presentation)(-template|-master)?$/

const FORMAT: Record<string, OdfFormat> = dict({ text: 'odt', spreadsheet: 'ods', presentation: 'odp' })

const ofMime = (mime: string | undefined) => {
  const m = MIMETYPE.exec((mime ?? '').trim())
  return m ? FORMAT[m[1]] : null
}

/**
 * The format of an OpenDocument package (its `mimetype` entry or manifest) or flat XML document
 * (`office:mimetype`), templates included; null when it is not a text, spreadsheet or presentation.
 */
export async function odfFormatOf(src: ZipArchive | string): Promise<OdfFormat | null> {
  if (typeof src === 'string') return ofMime(/<office:document\b[^>]*\boffice:mimetype\s*=\s*["']([^"']+)["']/.exec(src.slice(0, 8192))?.[1])
  if (!src.has('content.xml')) return null
  if (src.has('mimetype')) {
    const f = ofMime(await src.text('mimetype'))
    if (f) return f
  }
  if (!src.has('META-INF/manifest.xml')) return null
  const manifest = await src.text('META-INF/manifest.xml')
  // the entry of the package itself: <manifest:file-entry manifest:full-path="/" manifest:media-type="…"/>
  for (const e of manifest.matchAll(/<manifest:file-entry\b[^>]*>/g)) {
    if (/manifest:full-path\s*=\s*["']\/["']/.test(e[0])) return ofMime(/manifest:media-type\s*=\s*["']([^"']+)["']/.exec(e[0])?.[1])
  }
  return null
}

/**
 * A package encrypted as a whole (LibreOffice 24 and later): it holds `encrypted-package` instead of its parts, and
 * says what it is in `mimetype` or the manifest. Any kind of OpenDocument: templates and drawings too.
 */
export async function odfEncryptedWhole(src: ZipArchive): Promise<boolean> {
  if (!src.has('encrypted-package')) return false
  const kind = /^\s*application\/vnd\.oasis\.opendocument\./
  if (src.has('mimetype') && kind.test(await src.text('mimetype'))) return true
  if (!src.has('META-INF/manifest.xml')) return false
  return /manifest:media-type\s*=\s*["']application\/vnd\.oasis\.opendocument\./.test(await src.text('META-INF/manifest.xml'))
}

/** a text document in a package, not a template (.ott) or a master document (.odm): what `docxToOdt` writes back */
const NATIVE = 'application/vnd.oasis.opendocument.text'

/**
 * A text document (.odt) as the DOCX it is edited as when it is saved as .odt again (see `docxToOdt`), null for a file
 * that is not: a template, a master document. `odd`: why the file is one that changes cannot be put into.
 */
export async function odtToEdit(src: ZipArchive): Promise<{ file: Blob; lost?: string } | { odd: string } | null> {
  if (!src.has('mimetype') || (await src.text('mimetype')).trim() !== NATIVE) return null
  const pkg = await OdfPackage.open(src, true)
  const odd = pkg.source!.content.odd ?? pkg.source!.styles?.odd
  if (odd) return { odd }
  const rec = new OdtRecord()
  const file = await odtToDocx(pkg, rec)
  return rec.deep ? { odd: 'its text is nested too deep' } : { file, ...(pkg.lostObjects ? { lost: LOST_OBJECTS } : {}) }
}

/** what is said on saving a converted file whose charts or other embedded objects did not come with it */
const LOST_OBJECTS = 'Charts and other objects embedded in the OpenDocument file are not in the saved file: their pictures or boxes stand in their place'

/**
 * Converts an OpenDocument package (ZIP) or flat XML document to the Office Open XML file it opens as. `lost`: what of
 * it is not in that file.
 */
export async function odfToOoxml(src: ZipArchive | string, format: OdfFormat): Promise<{ file: Blob; lost?: string }> {
  const pkg = await OdfPackage.open(src)
  const file = await (format === 'odt' ? odtToDocx(pkg) : format === 'ods' ? odsToXlsx(pkg) : odpToPptx(pkg))
  return { file, ...(pkg.lostObjects ? { lost: LOST_OBJECTS } : {}) }
}
