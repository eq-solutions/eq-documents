/**
 * docx.pack — create a kit-styled Document and serialise it in whichever
 * context we are in. `toBlob` is the browser path (eq-field, eq-shell client);
 * `toBuffer` is the server path (eq-service, Netlify functions).
 */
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
  return new Document({
    creator: cleanLine(opts.creator ?? kit.tenant.displayName),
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

export function toBlob(doc: Document): Promise<Blob> {
  return Packer.toBlob(doc)
}

export function toBuffer(doc: Document): Promise<Buffer> {
  return Packer.toBuffer(doc)
}

export function toUint8Array(doc: Document): Promise<Uint8Array> {
  return Packer.toBuffer(doc).then((b) => new Uint8Array(b))
}
