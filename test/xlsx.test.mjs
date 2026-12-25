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

test('xlsxMasthead: logo keeps its stored shape and data starts below it', async () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('S')
  const next = xlsx.xlsxMasthead(wb, ws, acmeKit, { title: 'Register', subtitle: 'Site', logoBytes: PNG_1x1 })
  const s = await roundTrip(wb)
  const { ext } = s.getImages()[0].range
  assert.ok(Math.abs(ext.width / ext.height - 2000 / 723) < 0.05)
  assert.equal(s.getCell('A1').value, 'Register')
  assert.equal(s.getCell('A2').value, 'Site')
  assert.ok(next > Math.ceil(ext.height / 20), `first data row ${next} is clear of the logo`)
})

test('xlsxMasthead: a neutral kit has no logo and data starts at row 3', () => {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('S')
  assert.equal(xlsx.xlsxMasthead(wb, ws, neutralKit, { title: 'Register', logoBytes: PNG_1x1 }), 3)
  assert.equal(ws.getImages().length, 0)
})

test('a dark brand colour that already reads stays the Excel header fill', () => {
  const navyKit = { ...acmeKit, palette: { ...acmeKit.palette, primary: '203060', deep: '8070C0' } }
  const t = xlsx.xlsxTheme(navyKit)
  assert.equal(t.headerFill.fgColor.argb, 'FF203060')
  assert.equal(t.headerFont.color.argb, 'FFFFFFFF')
})
