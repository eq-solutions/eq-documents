/**
 * xlsx.tableSheet — one finished, branded table on a worksheet: logo (or company
 * name), title, one line of detail, headings, rows. For spreadsheets that are
 * handed to someone. Not for a file that is filled in and loaded back: an
 * importer expects its headings in row 1.
 */
import type ExcelJS from 'exceljs'
import type { LogoAsset, TenantBrandKit } from '@eq-solutions/contracts'
import { mutedInk } from '../docx/styles.js'
import { cleanLine, cleanText } from '../text.js'
import { imageKind } from '../image.js'
import { applyBodyRows, applyHeaderRow, xlsxTheme } from './theme.js'

export interface SheetColumn {
  header: string
  /** In characters, as Excel measures columns. */
  width: number
  /** Excel number format, e.g. '$#,##0.00' or 'd mmm yyyy'. */
  numFmt?: string
  /** Default 'left'. Use 'right' for amounts. Applies to the heading too. */
  align?: 'left' | 'center' | 'right'
}

export interface TableSheetOptions {
  /** The tab's name. Characters Excel forbids are dropped, and it is cut to 31. */
  name: string
  title: string
  /** One line under the title, e.g. "12 visits, made 14 Nov 2026". */
  detail?: string
  /** Bytes of kit.logos.light, fetched by the caller. Without them the company name is written instead. */
  logoBytes?: Uint8Array | ArrayBuffer | Buffer
  columns: SheetColumn[]
  rows: ExcelJS.CellValue[][]
}

/** The row holding the headings. Data starts on the next one. */
export const TABLE_HEADER_ROW = 5

const LOGO_BOX = { width: 170, height: 38 }

/** The largest size inside the box at the logo's own shape. Never enlarged. */
function fitLogo(asset: LogoAsset): { width: number; height: number } {
  const scale = Math.min(LOGO_BOX.width / asset.widthPx, LOGO_BOX.height / asset.heightPx, 1)
  return { width: Math.round(asset.widthPx * scale), height: Math.round(asset.heightPx * scale) }
}

/** A tab name Excel will take: at most 31 characters, not "History", not already in the workbook. */
function tabName(wb: ExcelJS.Workbook, asked: string): string {
  const clip = (s: string, n: number) => s.slice(0, n).replace(/^'+|'+$/g, '').trim()
  const clean = cleanLine(asked).replace(/[\\/?*[\]:]/g, ' ')
  const base = clip(clean, 31) || 'Sheet'
  const taken = new Set(['history', ...wb.worksheets.map((w) => w.name.toLowerCase())])
  let name = base
  for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${clip(base, 31 - ` (${n})`.length)} (${n})`
  return name
}

/** Adds the sheet to `wb` and returns it. Call once per tab. */
export function tableSheet(wb: ExcelJS.Workbook, kit: TenantBrandKit, opts: TableSheetOptions): ExcelJS.Worksheet {
  const theme = xlsxTheme(kit)
  const company = cleanLine(kit.tenant.displayName)
  const title = cleanLine(opts.title)
  const last = opts.columns.length
  const ws = wb.addWorksheet(tabName(wb, opts.name), {
    views: [{ state: 'frozen', ySplit: TABLE_HEADER_ROW }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: `${TABLE_HEADER_ROW}:${TABLE_HEADER_ROW}` },
    // In a footer & starts a code, so a real one is written twice.
    headerFooter: { oddFooter: `&L${company.replace(/&/g, '&&')}&RPage &P of &N` },
  })
  wb.creator ||= company
  wb.lastModifiedBy ||= company
  wb.title ||= title

  // Not merged, so a long title runs on over the empty cells beside it instead of being cut off.
  const line = (row: number, value: string, font: Partial<ExcelJS.Font>, height: number) => {
    const cell = ws.getCell(row, 1)
    cell.value = value
    cell.font = font
    cell.alignment = { vertical: 'middle' }
    ws.getRow(row).height = height
  }
  const asset = kit.logos.light
  // Read from the bytes: a logo address does not always end in its real type.
  const kind = opts.logoBytes ? imageKind(opts.logoBytes) : undefined
  const extension = kind === 'jpg' ? 'jpeg' : kind === 'bmp' ? undefined : kind
  if (opts.logoBytes && asset && extension) {
    const buffer = opts.logoBytes as unknown as ExcelJS.Buffer
    const id = wb.addImage({ buffer, extension })
    ws.addImage(id, { tl: { col: 0.05, row: 0.1 }, ext: fitLogo(asset) })
    ws.getRow(1).height = 36
  } else {
    line(1, company, { ...theme.titleFont, size: 12 }, 20)
  }
  line(2, title, theme.titleFont, 24)
  line(3, cleanLine(opts.detail), { ...theme.bodyFont, size: 9, color: { argb: `FF${mutedInk(kit)}` } }, 16)
  ws.getRow(4).height = 8

  opts.columns.forEach((c, i) => {
    ws.getColumn(i + 1).width = c.width
    ws.getCell(TABLE_HEADER_ROW, i + 1).value = cleanLine(c.header)
  })
  applyHeaderRow(ws.getRow(TABLE_HEADER_ROW), theme)
  opts.rows.forEach((row, r) => {
    row.slice(0, last).forEach((value, i) => {
      ws.getCell(TABLE_HEADER_ROW + 1 + r, i + 1).value = typeof value === 'string' ? cleanText(value) : value
    })
  })
  const end = TABLE_HEADER_ROW + opts.rows.length
  applyBodyRows(ws, theme, TABLE_HEADER_ROW + 1, end, last)
  for (let r = TABLE_HEADER_ROW; r <= end; r++) {
    opts.columns.forEach((c, i) => {
      const cell = ws.getCell(r, i + 1)
      const horizontal = c.align ?? 'left'
      // One step in from the border, so a right-aligned amount never touches the column beside it.
      cell.alignment = { vertical: 'middle', wrapText: true, horizontal, indent: horizontal === 'center' ? 0 : 1 }
      if (c.numFmt && r > TABLE_HEADER_ROW) cell.numFmt = c.numFmt
    })
  }
  ws.autoFilter = { from: { row: TABLE_HEADER_ROW, column: 1 }, to: { row: end, column: last } }
  return ws
}
