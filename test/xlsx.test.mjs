import { test } from 'node:test'
import assert from 'node:assert/strict'
import ExcelJS from 'exceljs'
import { xlsx } from '../dist/documents.esm.js'
import { acmeKit, neutralKit, paleTenantKit, PNG_1x1 } from './fixtures.mjs'

/** Style assertions run on a saved and re-read workbook, so they cover what Excel would open. */
async function roundTrip(wb) {
  const out = new ExcelJS.Workbook()
  await out.xlsx.load(await wb.xlsx.writeBuffer())
  return out.worksheets[0]
}

test('xlsxTheme: colours and fonts come from the kit', () => {
  const t = xlsx.xlsxTheme(acmeKit)
  assert.equal(t.headerFill.fgColor.argb, 'FF1F4E79')
  assert.equal(t.headerFont.color.argb, 'FFFFFFFF')
  assert.equal(t.zebraFill.fgColor.argb, 'FFEAF1FB')
  assert.equal(t.bodyFont.name, 'Calibri')
  assert.equal(t.titleFont.name, 'Roboto')
})

test('xlsxTheme: a near-white primary falls back to the deep colour, as in Word', () => {
  assert.equal(xlsx.xlsxTheme(paleTenantKit).headerFill.fgColor.argb, 'FF2E75B6')
})

test('header and body rows: fill, zebra on alternate rows only, borders on empty cells', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('S')
  const theme = xlsx.xlsxTheme(acmeKit)
  xlsx.applyHeaderRow(ws.addRow(['Name', 'Role']), theme)
  ws.addRow(['A', 'Lead'])
  ws.addRow(['B'])
  ws.addRow(['C', 'Crew'])
  xlsx.applyBodyRows(ws, theme, 2, 4, 2)
  const s = await roundTrip(wb)
  assert.equal(s.getCell('A1').fill.fgColor.argb, 'FF1F4E79')
  assert.equal(s.getCell('A1').font.bold, true)
  assert.equal(s.getCell('A2').fill?.fgColor, undefined)
  assert.equal(s.getCell('A3').fill.fgColor.argb, 'FFEAF1FB')
  assert.equal(s.getCell('A4').fill?.fgColor, undefined)
  assert.equal(s.getCell('B3').border.top.style, 'thin')
})

const sheet = (over = {}, kit = acmeKit) => {
  const wb = new ExcelJS.Workbook()
  xlsx.tableSheet(wb, kit, {
    name: 'Visits', title: 'Visit calendar', detail: '2 visits', logoBytes: PNG_1x1,
    columns: [{ header: 'Site', width: 30 }, { header: 'Cost', width: 12, numFmt: '$#,##0.00', align: 'right' }],
    rows: [['One', 12.5], ['Two', null]], ...over,
  })
  return wb
}

test('tableSheet: logo at its stored shape, title, detail, headings in row 5, then the rows', async () => {
  const s = await roundTrip(sheet())
  const { ext } = s.getImages()[0].range
  assert.ok(Math.abs(ext.width / ext.height - 2000 / 723) < 0.05)
  assert.ok(ext.height <= 38 && ext.width <= 170)
  assert.deepEqual([s.getCell('A1').value, s.getCell('A2').value, s.getCell('A3').value], [null, 'Visit calendar', '2 visits'])
  assert.equal(xlsx.TABLE_HEADER_ROW, 5)
  assert.deepEqual([s.getCell('A5').value, s.getCell('A6').value, s.getCell('B6').value], ['Site', 'One', 12.5])
  assert.equal(s.getCell('A5').fill.fgColor.argb, 'FF1F4E79')
  assert.equal(s.getCell('B6').numFmt, '$#,##0.00')
  assert.equal(s.getCell('B5').alignment.horizontal, 'right')
  assert.equal(s.getCell('B6').alignment.indent, 1)
  assert.equal(s.getCell('B7').border.top.style, 'thin', 'an empty cell keeps its border')
})

test('tableSheet: headings stay on screen, can be filtered, and repeat on each printed page', async () => {
  const s = await roundTrip(sheet())
  assert.equal(s.views[0].ySplit, 5)
  assert.equal(s.autoFilter, 'A5:B7')
  assert.equal(s.pageSetup.printTitlesRow, '5:5')
  assert.equal(s.pageSetup.fitToWidth, 1)
  assert.equal(s.pageSetup.paperSize, 9)
})

test('tableSheet: without a logo the company name is written, and & prints as &', async () => {
  const kit = { ...neutralKit, tenant: { ...neutralKit.tenant, displayName: 'A & B' } }
  const s = await roundTrip(sheet({}, kit))
  assert.equal(s.getImages().length, 0)
  assert.equal(s.getCell('A1').value, 'A & B')
  assert.match(s.headerFooter.oddFooter, /^&LA && B&R/)
})

test('tableSheet: a tab name Excel would refuse is cleaned, and pasted text cannot break the file', async () => {
  const s = await roundTrip(sheet({ name: "Site 1/2: [level] with a very long name", rows: [['bad\u0001text', 1], ['=1+1', 2]] }))
  assert.ok(s.name.length <= 31 && !/[\\/?*[\]:]/.test(s.name), s.name)
  assert.equal(s.getCell('A6').value, 'badtext')
  assert.equal(s.getCell('A7').value, '=1+1', 'typed text stays text, it is never run as a formula')
})

test('tableSheet: two tabs in one file, and the file names the company', () => {
  const wb = sheet()
  xlsx.tableSheet(wb, acmeKit, { name: 'Two', title: 'Two', columns: [{ header: 'A', width: 10 }], rows: [] })
  assert.equal(wb.worksheets.length, 2)
  assert.deepEqual([wb.creator, wb.lastModifiedBy, wb.title], ['Acme', 'Acme', 'Visit calendar'])
})

test('a dark brand colour that already reads stays the Excel header fill', () => {
  const navyKit = { ...acmeKit, palette: { ...acmeKit.palette, primary: '203060', deep: '8070C0' } }
  const t = xlsx.xlsxTheme(navyKit)
  assert.equal(t.headerFill.fgColor.argb, 'FF203060')
  assert.equal(t.headerFont.color.argb, 'FFFFFFFF')
})
