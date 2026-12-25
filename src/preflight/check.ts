/**
 * preflight — the six-line brand check, tenant-parametrised, in code.
 * Mirrors the chat-line discipline in eq-context rules/brand-check.md
 * ("Brand check: ✓ logo ✓ ratio ✓ palette ✓ fonts ✓ flat ✓ footer") but
 * against a kit instead of one company's fixed values, and inspectable by
 * CI on golden documents.
 *
 * `preflightDocx` unzips a generated .docx and reads document.xml,
 * styles.xml, header/footer parts and image extents so the check is on
 * what was actually written, not on what the caller intended.
 */
import JSZip from 'jszip'
import type { TenantBrandKit } from '@eq-solutions/contracts'
import { contrastRatio, textOn } from '../brand/contrast.js'
import { ALERT_AMBER, ALERT_INK, HAIRLINE, STATUS_COLOR, STATUS_TINT, tableHeadFill } from '../docx/primitives.js'
import { cleanLine } from '../text.js'
import { FALLBACK_FONT, mutedInk, softFill } from '../docx/styles.js'

export type CheckId = 'logo' | 'ratio' | 'palette' | 'fonts' | 'flat' | 'footer'

export interface CheckResult {
  id: CheckId
  pass: boolean
  /** False when there was nothing to compare against. Such a check never fails the document, but must not read as a tick. */
  checked?: boolean
  detail?: string
}

export interface PreflightResult {
  ok: boolean
  checks: CheckResult[]
  /** The one-line chat form: "Brand check: ✓ logo ✓ ratio ✗ palette → …" */
  line: string
}

/** What a document declares about itself. Fill from the generator, or let preflightDocx extract it. */
export interface DocumentFacts {
  /** URLs or storage paths of every image placed as a logo. Empty when the kit has no logo. */
  logoSources?: string[]
  /** Bytes of every kit logo embedded in the file. */
  logoImages?: Uint8Array[]
  /** Placed logo sizes (px or EMU — only the ratio matters). */
  logoPlacements?: Array<{ width: number; height: number }>
  /** Every colour hex used for text, fills, borders. Uppercase bare hex. */
  usedHex: string[]
  /** Every font family name used. */
  usedFonts: string[]
  /** Any gradient / shadow / glow / effect present. */
  hasEffects: boolean
  /** Footer part present and containing the legal name. */
  hasFooter: boolean
  footerText?: string
}

/** Colours a kit legitimately permits beyond its palette. */
export function allowedHex(kit: TenantBrandKit): Set<string> {
  const s = new Set<string>([
    kit.palette.primary,
    kit.palette.deep,
    kit.palette.ice,
    softFill(kit),
    tableHeadFill(kit),
    kit.palette.ink,
    'FFFFFF',
    HAIRLINE,
    ALERT_AMBER,
    ALERT_INK,
    ...Object.values(STATUS_TINT),
    ...Object.values(STATUS_COLOR),
    mutedInk(kit),
    'AUTO',
  ])
  if (kit.palette.accent) s.add(kit.palette.accent)
  return s
}

export interface PreflightOptions {
  /** Bytes of the logo(s) the document should carry. Without them (or `logoSources`) a placed logo is reported as not checked. */
  logoBytes?: Uint8Array | ArrayBuffer | Array<Uint8Array | ArrayBuffer>
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((v, i) => v === b[i])
}

function toBytes(v: Uint8Array | ArrayBuffer): Uint8Array {
  return v instanceof Uint8Array ? v : new Uint8Array(v)
}

export function preflight(kit: TenantBrandKit, facts: DocumentFacts, opts: PreflightOptions = {}): PreflightResult {
  const checks: CheckResult[] = []

  // 1 logo — every placed logo must be one of the kit's assets (or none when the kit has none).
  const kitLogoUrls = [kit.logos.light?.url, kit.logos.dark?.url, kit.logos.mark?.url].filter(Boolean) as string[]
  const badLogos = (facts.logoSources ?? []).filter((u) => !kitLogoUrls.includes(u))
  const expectedLogos = opts.logoBytes === undefined ? undefined : (Array.isArray(opts.logoBytes) ? opts.logoBytes : [opts.logoBytes]).map(toBytes)
  const wrongImages = expectedLogos ? (facts.logoImages ?? []).filter((img) => !expectedLogos.some((e) => sameBytes(e, img))) : []
  const placed = Math.max(facts.logoPlacements?.length ?? 0, facts.logoImages?.length ?? 0)
  // An embedded logo no longer knows its URL, so without something to compare it with we cannot say it is right.
  const logoChecked = placed === 0 || facts.logoSources !== undefined || (expectedLogos !== undefined && facts.logoImages?.length === placed)
  checks.push({
    id: 'logo',
    pass: badLogos.length === 0 && wrongImages.length === 0,
    checked: logoChecked,
    detail: badLogos.length ? `logo not from kit: ${badLogos.join(', ')}` : wrongImages.length ? 'embedded logo is not the expected image' : logoChecked ? undefined : 'not checked',
  })

  // 2 ratio — placed logos keep the stored aspect ratio of one of the kit's logos within 2 %.
  const ratios = [kit.logos.light, kit.logos.dark, kit.logos.mark].flatMap((l) => (l ? [l.widthPx / l.heightPx] : []))
  const badRatio = (facts.logoPlacements ?? []).filter((p) => ratios.length > 0 && !ratios.some((r) => Math.abs(p.width / p.height - r) / r <= 0.02))
  checks.push({ id: 'ratio', pass: badRatio.length === 0, detail: badRatio.length ? `logo stretched: ${badRatio.map((p) => `${p.width}×${p.height}`).join(', ')}` : undefined })

  // 3 palette — only kit colours, and readable text on whichever fill
  // headCell() (primitives.ts) actually used. tableHeadFill() may fall back
  // to palette.deep for an out-of-band primary (the header-fill intensity
  // guard) and headCell() calls textOn(fill, ink) against that same fill, so
  // the check must grade that real choice, not assume primary/white regardless of the kit.
  const allowed = allowedHex(kit)
  const foreign = [...new Set(facts.usedHex.map((h) => h.toUpperCase()))].filter((h) => !allowed.has(h))
  const headFill = tableHeadFill(kit)
  const headFg = textOn(headFill, kit.palette.ink)
  const headContrast = contrastRatio(headFg, headFill)
  const paletteDetail = foreign.length ? `colours outside kit: ${foreign.join(', ')}` : headContrast < 4.5 ? `${headFg === 'FFFFFF' ? 'white' : 'ink'} on header fill is ${headContrast.toFixed(1)}:1` : undefined
  checks.push({ id: 'palette', pass: foreign.length === 0 && headContrast >= 4.5, detail: paletteDetail })

  // 4 fonts — the kit's three families, plus FALLBACK_FONT (the font-fallback
  // safety net's eastAsia/cs pin for a heading/docBody font outside SAFE_FONTS).
  const kitFonts = new Set([kit.fonts.heading, kit.fonts.body, kit.fonts.docBody, FALLBACK_FONT])
  const badFonts = [...new Set(facts.usedFonts)].filter((f) => !kitFonts.has(f))
  checks.push({ id: 'fonts', pass: badFonts.length === 0, detail: badFonts.length ? `fonts outside kit: ${badFonts.join(', ')}` : undefined })

  // 5 flat
  checks.push({ id: 'flat', pass: !facts.hasEffects, detail: facts.hasEffects ? 'gradient/shadow/effect present' : undefined })

  // 6 footer — present, carries the legal name; never a different company's name.
  const footerOk = facts.hasFooter && (facts.footerText ?? '').includes(cleanLine(kit.tenant.legalName).replace(/\s+/g, ' '))
  checks.push({ id: 'footer', pass: footerOk, detail: !facts.hasFooter ? 'no footer' : footerOk ? undefined : `footer does not carry "${kit.tenant.legalName}"` })

  const ok = checks.every((c) => c.pass)
  const line = 'Brand check: ' + checks.map((c) => (c.pass && c.checked === false ? `– ${c.id} (not checked)` : c.pass ? `✓ ${c.id}` : `✗ ${c.id} → ${c.detail ?? 'failed'}`)).join(' ')
  return { ok, checks, line }
}

const HEX_ATTR = /w:(?:color|fill|themeColor)="([0-9A-Fa-f]{6}|auto)"/g
const TEXT_COLOUR = /<w:color\b[^>]*\bw:val="([0-9A-Fa-f]{6}|auto)"/g
const FONT_ATTR = /w:(?:ascii|hAnsi|cs|eastAsia)="([^"]+)"/g
const EFFECT_TAGS = /<w:(?:shadow|glow|reflection|effect|gradFill|outline|emboss|imprint)[\s/>]|<a:gradFill|<a:effectLst>\s*<a:/
// Whole <w:drawing> blocks, so an extent can be paired with its own docPr — a
// signature or photo (primitives.ts's imageRun, no altText) carries no
// docPr name and must never be graded as a logo's aspect ratio.
const DRAWING_BLOCK = /<w:drawing>[\s\S]*?<\/w:drawing>/g
const KIT_LOGO_DOC_PR = /<wp:docPr[^>]*\bname="kit-logo"/
const EMBED = /<a:blip\b[^>]*\br:embed="([^"]+)"/
const EXTENT = /<wp:extent\s+cx="(\d+)"\s+cy="(\d+)"/

/**
 * The part of styles.xml this kit is responsible for: document defaults and
 * the Doc* styles. The docx library also writes unused built-in styles
 * (Heading1, Hyperlink…) in Word's own blues; grading those would fail every document.
 */
function kitStyles(xml: string): string {
  const defaults = xml.match(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/)?.[0] ?? ''
  const own = xml.match(/<w:style\b[^>]*\bw:styleId="Doc[A-Z][^"]*"[\s\S]*?<\/w:style>/g) ?? []
  return defaults + own.join('')
}

function decodeXml(s: string): string {
  return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')
}

/** Bytes of the image a relationship id points to, from the part that uses it. */
async function embeddedImage(zip: JSZip, part: string, relId: string): Promise<Uint8Array | undefined> {
  const rels = await zip.file(part.replace(/^word\//, 'word/_rels/') + '.rels')?.async('string')
  const rel = rels?.match(/<Relationship\b[^>]*>/g)?.find((r) => r.includes(`Id="${relId}"`))
  const target = rel?.match(/\bTarget="([^"]+)"/)?.[1]
  return target ? zip.file(target.startsWith('/') ? target.slice(1) : `word/${target}`)?.async('uint8array') : undefined
}

/** Extract DocumentFacts from a generated .docx. Logo bytes are returned (`logoImages`) because the URL is gone once embedded. */
export async function extractFacts(docx: Uint8Array | ArrayBuffer | Blob): Promise<DocumentFacts> {
  const zip = await JSZip.loadAsync(docx as Uint8Array)
  const parts = Object.keys(zip.files).filter((p) => /^word\/(document|styles|header\d*|footer\d*|numbering)\.xml$/.test(p))
  const usedHex = new Set<string>()
  const usedFonts = new Set<string>()
  let hasEffects = false
  let hasFooter = false
  let footerText = ''
  const logoPlacements: Array<{ width: number; height: number }> = []
  const logoImages: Uint8Array[] = []
  for (const part of parts) {
    const xml = await zip.file(part)!.async('string')
    for (const m of xml.matchAll(HEX_ATTR)) usedHex.add(m[1].toUpperCase())
    for (const m of (part === 'word/styles.xml' ? kitStyles(xml) : xml).matchAll(TEXT_COLOUR)) usedHex.add(m[1].toUpperCase())
    for (const m of xml.matchAll(FONT_ATTR)) usedFonts.add(m[1])
    if (EFFECT_TAGS.test(xml)) hasEffects = true
    for (const block of xml.matchAll(DRAWING_BLOCK)) {
      if (!KIT_LOGO_DOC_PR.test(block[0])) continue // signature/photo — not a logo, skip the ratio check
      const m = EXTENT.exec(block[0])
      if (m) logoPlacements.push({ width: Number(m[1]), height: Number(m[2]) })
      const relId = EMBED.exec(block[0])?.[1]
      const image = relId ? await embeddedImage(zip, part, relId) : undefined
      if (image) logoImages.push(image)
    }
    if (/^word\/footer\d*\.xml$/.test(part)) {
      hasFooter = true
      footerText += decodeXml(xml.replace(/<[^>]+>/g, ' '))
    }
  }
  return { usedHex: [...usedHex], usedFonts: [...usedFonts], hasEffects, hasFooter, footerText: footerText.replace(/\s+/g, ' ').trim(), logoPlacements, logoImages }
}

/** Run the six checks against the bytes of a generated .docx. */
export async function preflightDocx(kit: TenantBrandKit, docx: Uint8Array | ArrayBuffer | Blob, opts?: PreflightOptions): Promise<PreflightResult> {
  return preflight(kit, await extractFacts(docx), opts)
}
