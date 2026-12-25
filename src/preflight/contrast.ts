/**
 * preflight.contrast — finds text that is too close in colour to what is behind
 * it, in the XML actually written. Walks the parts once, tracking the fill in
 * force (run shading, then paragraph, then table cell, then the white page) and
 * the text colour in force (run, then styles, then document defaults).
 *
 * Limits: shading set by a Word table style, and text over a picture, are not seen.
 * Text left on automatic colour is skipped: Word picks black or white itself.
 */
import { contrastRatio } from '../brand/contrast.js'

export interface HardToRead {
  text: string
  /** Text colour and the fill behind it, uppercase bare hex. */
  colour: string
  fill: string
  ratio: number
}

interface TextProps {
  colour?: string
  fill?: string
  /** Half-points. */
  size?: number
  bold?: boolean
}

const attr = (tag: string, name: string): string | undefined => new RegExp(`\\bw:${name}="([^"]*)"`).exec(tag)?.[1]
const hex = (v: string | undefined): string | undefined => (v && /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : undefined)
const isOn = (tag: string): boolean => !/^(0|false|off)$/.test(attr(tag, 'val') ?? '1')

/** Read one property tag into `p`. */
function readProp(p: TextProps, name: string, tag: string): void {
  if (name === 'w:color') p.colour = hex(attr(tag, 'val')) ?? 'AUTO'
  else if (name === 'w:shd') p.fill = hex(attr(tag, 'fill'))
  else if (name === 'w:sz') p.size = Number(attr(tag, 'val'))
  else if (name === 'w:b') p.bold = isOn(tag)
}

function readProps(xml: string): TextProps {
  const p: TextProps = {}
  for (const m of xml.matchAll(/<(w:(?:color|shd|sz|b))\b[^>]*>/g)) readProp(p, m[1], m[0])
  return p
}

/** Set values of `over` win; unset ones fall through to `base`. */
function merge(base: TextProps, over: TextProps): TextProps {
  return { colour: over.colour ?? base.colour, fill: over.fill ?? base.fill, size: over.size ?? base.size, bold: over.bold ?? base.bold }
}

export interface StyleReader {
  /** Document defaults plus the paragraph style (or the default one). */
  paragraph(id?: string): TextProps
  /** Only what the character style itself sets. */
  character(id?: string): TextProps
}

/** Resolves style ids to text properties, following basedOn. */
export function styleReader(stylesXml: string): StyleReader {
  const defaults = readProps(stylesXml.match(/<w:rPrDefault>[\s\S]*?<\/w:rPrDefault>/)?.[0] ?? '')
  const styles = new Map<string, { basedOn?: string; props: TextProps }>()
  let normal: string | undefined
  for (const m of stylesXml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const id = attr(m[1], 'styleId')
    if (!id) continue
    if (attr(m[1], 'type') === 'paragraph' && /^(1|true|on)$/.test(attr(m[1], 'default') ?? '')) normal = id
    styles.set(id, { basedOn: /<w:basedOn\b[^>]*\bw:val="([^"]*)"/.exec(m[2])?.[1], props: readProps(m[2]) })
  }
  const resolve = (id: string | undefined, depth = 0): TextProps => {
    const s = id === undefined ? undefined : styles.get(id)
    return s && depth < 12 ? merge(resolve(s.basedOn, depth + 1), s.props) : {}
  }
  return { paragraph: (id) => merge(defaults, resolve(id ?? normal)), character: (id) => resolve(id) }
}

/** Text in one document part that misses WCAG AA: 4.5:1, or 3:1 at 18 pt and up (14 pt bold). */
export function hardToRead(xml: string, styles: StyleReader): HardToRead[] {
  const found = new Map<string, HardToRead>()
  const cells: Array<string | undefined> = []
  // Text boxes nest whole paragraphs inside a run, so both are stacks.
  const paras: TextProps[] = []
  const runs: TextProps[] = []
  const open: string[] = []
  for (const m of xml.matchAll(/<(\/?)([\w:]+)([^>]*?)(\/?)>([^<]*)/g)) {
    const [tag, close, name, , selfClosing, text] = m
    if (close) {
      open.pop()
      if (name === 'w:tc') cells.pop()
      else if (name === 'w:p') paras.pop()
      else if (name === 'w:r') runs.pop()
      continue
    }
    const parent = open[open.length - 1]
    const grandparent = open[open.length - 2]
    if (!selfClosing) {
      open.push(name)
      if (name === 'w:tc') cells.push(undefined)
      else if (name === 'w:p') paras.push(styles.paragraph())
      else if (name === 'w:r') runs.push({})
    }
    const para = paras[paras.length - 1]
    const run = runs[runs.length - 1]
    if (parent === 'w:tcPr' && name === 'w:shd') cells[cells.length - 1] = hex(attr(tag, 'fill'))
    else if (parent === 'w:pPr' && para) {
      if (name === 'w:pStyle') Object.assign(para, styles.paragraph(attr(tag, 'val')))
      else if (name === 'w:shd') para.fill = hex(attr(tag, 'fill'))
    } else if (parent === 'w:rPr' && run && grandparent === 'w:r') {
      if (name === 'w:rStyle') Object.assign(run, styles.character(attr(tag, 'val')))
      else readProp(run, name, tag)
    } else if (name === 'w:t' && text.trim() && para) {
      const p = merge(para, run ?? {})
      if (!p.colour || p.colour === 'AUTO') continue
      const fill = p.fill ?? [...cells].reverse().find((c) => c !== undefined) ?? 'FFFFFF'
      const ratio = contrastRatio(p.colour, fill)
      const size = p.size ?? 20
      const large = size >= 36 || (p.bold === true && size >= 28)
      const key = `${p.colour}/${fill}`
      if (ratio < (large ? 3 : 4.5) && !found.has(key)) found.set(key, { text: text.trim().slice(0, 40), colour: p.colour, fill, ratio })
    }
  }
  return [...found.values()]
}
