/**
 * xlsx.theme — exceljs styling from a TenantBrandKit. Lifted from the one
 * genuinely tenant-branded spreadsheet in the suite today (eq-shell
 * netlify/functions/_shared/compliance-register.ts) so eq-service's exports
 * get the same look. ESM-only: not part of the IIFE build.
 */
import type ExcelJS from 'exceljs'
import type { TenantBrandKit } from '@eq-solutions/contracts'
import { luminance, readableText, textOn } from '../brand/contrast.js'
import { HEADER_FILL_LUMINANCE_MAX, readableFill } from '../docx/primitives.js'
import { brandText, softFill } from '../docx/styles.js'

type Fill = ExcelJS.Fill
type Font = Partial<ExcelJS.Font>
type Borders = Partial<ExcelJS.Borders>

export interface XlsxTheme {
  headerFill: Fill
  headerFont: Font
  zebraFill: Fill
  bodyFont: Font
  titleFont: Font
  border: Borders
}

const argb = (hex: string) => `FF${hex}`

export function xlsxTheme(kit: TenantBrandKit): XlsxTheme {
  const { primary, deep, ink } = kit.palette
  // The same stripe Word uses: ice, lightened when it is too dark to sit behind text.
  const stripe = softFill(kit)
  // Too pale to look like a header: use deep, as Word does. A dark primary stays: white text reads on it.
  const headFill = readableFill(luminance(primary) > HEADER_FILL_LUMINANCE_MAX ? deep : primary, ink)
  const thin: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: argb('CCCCCC') } }
  return {
    headerFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(headFill) } },
    headerFont: { name: kit.fonts.docBody, bold: true, color: { argb: argb(textOn(headFill, ink)) }, size: 10 },
    zebraFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(stripe) } },
    bodyFont: { name: kit.fonts.docBody, color: { argb: argb(readableText(ink, stripe)) }, size: 10 },
    titleFont: { name: kit.fonts.heading, bold: true, color: { argb: argb(brandText(kit, 'primary')) }, size: 16 },
    border: { top: thin, bottom: thin, left: thin, right: thin },
  }
}

/** Style a header row: brand fill, contrasting bold text, hairline borders. */
export function applyHeaderRow(row: ExcelJS.Row, theme: XlsxTheme): void {
  row.eachCell((cell) => {
    cell.fill = theme.headerFill
    cell.font = theme.headerFont
    cell.border = theme.border
    cell.alignment = { vertical: 'middle' }
  })
}

/** Style body rows `from`..`to` (1-based, inclusive): body font, zebra on even offsets, hairline borders. */
export function applyBodyRows(ws: ExcelJS.Worksheet, theme: XlsxTheme, from: number, to: number, columns: number): void {
  for (let r = from; r <= to; r++) {
    const row = ws.getRow(r)
    const zebra = (r - from) % 2 === 1
    for (let c = 1; c <= columns; c++) {
      const cell = row.getCell(c)
      cell.font = theme.bodyFont
      cell.border = theme.border
      if (zebra) cell.fill = theme.zebraFill
    }
  }
}
