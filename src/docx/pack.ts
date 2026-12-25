/**
 * docx.pack — create a kit-styled Document and serialise it in whichever
 * context we are in. `toBlob` is the browser path (eq-field, eq-shell client);
 * `toBuffer` is the server path (eq-service, Netlify functions).
 */
import JSZip from 'jszip'
import { Document, Packer, type ISectionOptions } from 'docx'
import type { TenantBrandKit } from '@eq-solutions/contracts'
import { cleanLine } from '../text.js'
import { docxStyles } from './styles.js'
import { footer, pageA4 } from './primitives.js'
import { pageHeader, type PageHeaderOptions } from './layout.js'

export interface CreateDocumentOptions {
  /** Document sections. `properties` defaults to A4/2 cm and `footers.default` to the kit footer unless given. */
  sections: ISectionOptions[]
  title?: string
  creator?: string
  description?: string
  /** Append page-number fields (`Page N of M`) to the default kit footer. Default false — see `FooterOptions`. Ignored on any section that provides its own `footers`. */
  pageNumbers?: boolean
  /** Running page header on every section that doesn't provide its own `headers`. Omit for none. */
  header?: PageHeaderOptions
}

/** New Document with the kit's named styles, A4 page setup and legal footer applied to every section that doesn't override them. */
export function createDocument(kit: TenantBrandKit, opts: CreateDocumentOptions): Document {
  const kitFooter = footer(kit, { pageNumbers: opts.pageNumbers })
  const kitHeader = opts.header ? pageHeader(kit, opts.header) : undefined
  const creator = cleanLine(opts.creator ?? kit.tenant.displayName)
  return new Document({
    creator,
    lastModifiedBy: creator, // otherwise the library writes "Un-named"
    title: opts.title === undefined ? undefined : cleanLine(opts.title),
    description: opts.description === undefined ? undefined : cleanLine(opts.description),
    styles: docxStyles(kit),
    sections: opts.sections.map((s) => ({
      ...s,
      properties: s.properties ?? pageA4(),
      footers: s.footers ?? { default: kitFooter },
      headers: s.headers ?? (kitHeader ? { default: kitHeader } : undefined),
    })),
  })
}

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const PICTURE_ID = /(<wp:docPr\b[^>]*?\bid=")[^"]*(")/g
const BOOKMARK_ID = /(<w:bookmark(Start|End)\b[^>]*?\bw:id=")([^"]*)(")/g

/**
 * The docx library gives every picture and every bookmark id 1. The file format
 * requires each to be unique, across the body, headers and footers. Renumbering
 * what was written also covers pictures an app placed with the library's own ImageRun.
 * Returns undefined when there is nothing to change.
 */
async function withUniqueIds(bytes: Uint8Array): Promise<Uint8Array | undefined> {
  const zip = await JSZip.loadAsync(bytes)
  let pictures = 0
  let bookmarks = 0
  for (const name of Object.keys(zip.files).filter((p) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(p))) {
    const xml = await zip.file(name)!.async('string')
    if (!xml.includes('<wp:docPr') && !xml.includes('<w:bookmarkStart')) continue
    // An end mark takes the number of the latest open start that had the same id.
    const openMarks = new Map<string, number[]>()
    const fixed = xml
      .replace(PICTURE_ID, (_, before, after) => `${before}${++pictures}${after}`)
      .replace(BOOKMARK_ID, (all, before, kind, id, after) => {
        const waiting = openMarks.get(id) ?? []
        openMarks.set(id, waiting)
        if (kind === 'Start') waiting.push(++bookmarks)
        const n = kind === 'Start' ? bookmarks : waiting.pop()
        return n === undefined ? all : `${before}${n}${after}`
      })
    zip.file(name, fixed)
  }
  return pictures > 1 || bookmarks > 1 ? zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }) : undefined
}

export async function toBlob(doc: Document): Promise<Blob> {
  const blob = await Packer.toBlob(doc)
  // Through bytes, not the Blob itself: jszip can only read a Blob where FileReader exists.
  const fixed = await withUniqueIds(new Uint8Array(await blob.arrayBuffer()))
  return fixed ? new Blob([fixed as BlobPart], { type: DOCX_MIME }) : blob
}

export async function toUint8Array(doc: Document): Promise<Uint8Array> {
  const bytes = new Uint8Array(await Packer.toBuffer(doc))
  return (await withUniqueIds(bytes)) ?? bytes
}

export async function toBuffer(doc: Document): Promise<Buffer> {
  return Buffer.from(await toUint8Array(doc))
}
