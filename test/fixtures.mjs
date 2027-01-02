// Synthetic tenants only. No real tenant's values live in this repo — a real
// tenant's brand is that tenant's row in canonical, not test data.
import { readFileSync } from 'node:fs'
import { NEUTRAL_BRAND_KIT } from '@eq-solutions/contracts'

/** The pixels a camera saves for each EXIF orientation of one upright picture with four different corners. */
export const turnedPixels = (orientation) => readFileSync(new URL(`../proof/turned/${orientation}.jpg`, import.meta.url))

/** A JPEG marked with an EXIF orientation, as a camera writes it. `little` picks the byte order. */
export function tagged(jpg, orientation, little = false) {
  const tiff = Buffer.alloc(26)
  tiff.write(little ? 'II' : 'MM', 0, 'latin1')
  const u16 = (v, at) => (little ? tiff.writeUInt16LE(v, at) : tiff.writeUInt16BE(v, at))
  const u32 = (v, at) => (little ? tiff.writeUInt32LE(v, at) : tiff.writeUInt32BE(v, at))
  u16(42, 2)
  u32(8, 4) // where the one-entry directory starts
  u16(1, 8)
  u16(0x0112, 10) // Orientation, a SHORT, one value
  u16(3, 12)
  u32(1, 14)
  u16(orientation, 18)
  const body = Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), tiff])
  const app1 = Buffer.concat([Buffer.from([0xff, 0xe1, (body.length + 2) >> 8, (body.length + 2) & 255]), body])
  return Buffer.concat([jpg.subarray(0, 2), app1, jpg.subarray(2)])
}

export const acmeTenant = { id: '00000000-0000-0000-0000-00000000acc1', slug: 'acme', name: 'Acme', legalName: 'Acme Pty Ltd' }

/** Structured (post-migration) branding row. */
export const acmeBranding = {
  palette: { primary: '1F4E79', deep: '2E75B6', ice: 'EAF1FB', ink: '1B1B24', accent: 'C0504D' },
  logos: { light: { url: 'https://example.test/acme/logo.png', widthPx: 2000, heightPx: 723, mime: 'image/png' } },
  fonts: { heading: 'Roboto', body: 'Roboto', docBody: 'Calibri' },
  legal: { abn: '11 111 111 111', address: '1 Test St, Sydney NSW 2000', phone: '(02) 0000 0000' },
  // auth-gate flags that must be ignored
  rememberMeDays: 7,
  coreOnly: true,
}

/** Legacy (pre-migration) branding row, shaped like canonical today. */
export const legacyBranding = {
  palette: { primary: '1F4E79', deep: '2E75B6', ice: 'EAF1FB', ink: '1B1B24' },
  hubLogo: 'https://example.test/acme/hub.png',
  gateLogo: '<img src="https://example.test/acme/doc-logo.png" alt="Acme" style="height:64px;width:auto" />',
  gateLogoDark: 'https://example.test/acme/doc-logo-dark.png',
  orgName: 'Acme Field',
}

export const acmeKit = {
  kitVersion: 1,
  tenant: { id: acmeTenant.id, slug: 'acme', legalName: 'Acme Pty Ltd', displayName: 'Acme' },
  palette: acmeBranding.palette,
  logos: acmeBranding.logos,
  fonts: acmeBranding.fonts,
  legal: acmeBranding.legal,
  policy: { flat: true },
  complete: true,
}

export const neutralKit = { ...NEUTRAL_BRAND_KIT, tenant: { id: 'n', slug: 'nobody', legalName: 'Nobody Pty Ltd', displayName: 'Nobody' } }

// --- Guard fixtures: eq-context/eq/documents/auto-applied-layout-design-2026-09-27.md §2 ---

/** Wordmark-shaped logo (very wide, short) — masthead()'s width guard exists for exactly this shape. */
export const wordmarkKit = {
  ...acmeKit,
  tenant: { ...acmeKit.tenant, id: 'wordmark-1', slug: 'wordmark', legalName: 'Wordmark Co Pty Ltd', displayName: 'Wordmark Co' },
  logos: { light: { url: 'https://example.test/wordmark/logo.png', widthPx: 3000, heightPx: 400, mime: 'image/png' } },
}

/** Primary is near-white — too pale to read as a header fill. The header-fill intensity guard should fall back to palette.deep. */
export const paleTenantKit = {
  ...acmeKit,
  tenant: { ...acmeKit.tenant, id: 'pale-1', slug: 'pale', legalName: 'Pale Co Pty Ltd', displayName: 'Pale Co' },
  palette: { primary: 'F5F6F8', deep: '2E75B6', ice: 'EAF1FB', ink: '1B1B24', accent: 'C0504D' },
}

/** Primary is near-black — reads as an oversized black bar. Same guard, opposite band edge. */
export const inkTenantKit = {
  ...acmeKit,
  tenant: { ...acmeKit.tenant, id: 'ink-1', slug: 'inkco', legalName: 'Ink Co Pty Ltd', displayName: 'Ink Co' },
  palette: { primary: '050505', deep: '2E75B6', ice: 'EAF1FB', ink: '1B1B24', accent: 'C0504D' },
}

/** Heading font nobody ships by default — the font-fallback safety net's case. docBody stays a safe font (already gated upstream by DOC_BODY_SAFE_FONTS). */
export const unusualFontKit = {
  ...acmeKit,
  tenant: { ...acmeKit.tenant, id: 'display-font-1', slug: 'display-font', legalName: 'Display Font Co Pty Ltd', displayName: 'Display Font Co' },
  fonts: { heading: 'Brush Script MT', body: 'Brush Script MT', docBody: 'Calibri' },
}

/** 1×1 transparent PNG. */
export const PNG_1x1 = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
)

/** A pale primary and a mid-tone deep: unreadable as text on white unless darkened. */
export const paleTextKit = {
  ...acmeKit,
  tenant: { ...acmeKit.tenant, id: 'pale-text-1', slug: 'pale-text', legalName: 'Yellow Co Pty Ltd', displayName: 'Yellow Co' },
  palette: { primary: 'FFE066', deep: 'C79A00', ice: 'FFF8DC', ink: '1A1A2E' },
}

/** A light sky blue: 2.7:1 on white, under even the large-text minimum. */
export const skyKit = {
  ...acmeKit,
  tenant: { ...acmeKit.tenant, id: 'sky-1', slug: 'sky', legalName: 'Sky Co Pty Ltd', displayName: 'Sky Co' },
  palette: { primary: '3DA8D8', deep: '2986B4', ice: 'EAF5FB', ink: '1A1A2E' },
}
