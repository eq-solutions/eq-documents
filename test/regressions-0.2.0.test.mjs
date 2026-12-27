// One test per fault fixed in v0.2.0. Each fails against v0.1.20.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { runInNewContext } from 'node:vm'
import JSZip from 'jszip'
import ExcelJS from 'exceljs'
import { brand, docx, preflight, xlsx } from '../dist/documents.esm.js'
import { acmeKit, acmeTenant, PNG_1x1 } from './fixtures.mjs'

const build = (children) => docx.toUint8Array(docx.createDocument(acmeKit, { sections: [{ children }] }))
const read = async (bytes) => JSZip.loadAsync(bytes)
const xmlOf = async (bytes) => (await read(bytes)).file('word/document.xml').async('string')
const media = async (bytes) => Object.keys((await read(bytes)).files).filter((p) => p.startsWith('word/media/'))
const extent = (xml) => xml.match(/<wp:extent cx="(\d+)" cy="(\d+)"/).slice(1).map((n) => Math.round(n / 9525))

/** Headers only: enough to say what the file is and how big. */
function png(width, height) {
  const b = Buffer.from(PNG_1x1)
  b.writeUInt32BE(width, 16)
  b.writeUInt32BE(height, 20)
  return b
}
/** An APP0 block, then a start-of-frame carrying the size. */
function jpeg(width, height) {
  return Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0xff, 0xc0, 0, 11, 8, height >> 8, height & 255, width >> 8, width & 255, 1, 1, 0x11, 0, 0xff, 0xd9])
}
const SVG = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="4"/>')
const WEBP = Buffer.from('RIFF\0\0\0\0WEBPVP8 ', 'latin1')

test('photoGrid: a photo keeps its own shape inside the box', async () => {
  for (const [bytes, mime, want] of [
    [png(900, 1200), 'image/png', [162, 216]],
    [jpeg(900, 1200), 'image/jpeg', [162, 216]],
    [jpeg(1600, 900), 'image/jpeg', [288, 162]],
    [png(1200, 900), 'image/png', [288, 216]],
  ]) {
    assert.deepEqual(extent(await xmlOf(await build([docx.photoGrid(acmeKit, { photos: [{ bytes, mime }] })]))), want)
  }
})

test('a logo Word cannot show is left out and the brand check says it is missing', async (t) => {
  const warn = t.mock.method(console, 'warn', () => {})
  for (const bytes of [SVG, WEBP]) {
    const out = await build([docx.masthead(acmeKit, { title: 'T', logoBytes: bytes })])
    assert.deepEqual(await media(out), [])
    const r = await preflight.preflightDocx(acmeKit, out, { logoBytes: bytes })
    assert.equal(r.ok, false)
    assert.match(r.line, /logo is missing/)
  }
  assert.equal(warn.mock.callCount(), 2)
})

test('the logo file type comes from its bytes, whatever the kit calls it', async () => {
  const kit = { ...acmeKit, logos: { light: { ...acmeKit.logos.light, mime: 'image/svg+xml' } } }
  const out = await build([docx.masthead(kit, { title: 'T', logoBytes: jpeg(200, 72) })])
  assert.match((await media(out)).join(), /\.jpg$/)
})

test('a document without the logo it was meant to carry does not tick logo', async () => {
  const out = await build([docx.body('x')])
  assert.equal((await preflight.preflightDocx(acmeKit, out, { logoBytes: PNG_1x1 })).checks.find((c) => c.id === 'logo').pass, false)
})

test('a legacy logo address with no file type is still measured and kept', async () => {
  for (const url of ['https://example.test/logo?id=1', 'data:image/jpeg;base64,AAAA', 'data:image/webp;base64,AAAA']) {
    const result = brand.normalise(acmeTenant, { hubLogo: url })
    const kit = await brand.withMeasuredLogos(result, async () => ({ widthPx: 10, heightPx: 4 }))
    assert.equal(kit.logos.light?.url, url)
  }
})

test('tableSheet: clashing and reserved tab names get a number', () => {
  const wb = new ExcelJS.Workbook()
  const add = (name) => xlsx.tableSheet(wb, acmeKit, { name, title: 'T', columns: [{ header: 'A', width: 10 }], rows: [] }).name
  const long = 'Maintenance visits for the north'
  assert.equal(add(long + ' A'), long.slice(0, 31))
  assert.equal(add(long + ' B'), `${long.slice(0, 27).trim()} (2)`)
  assert.equal(add('History'), 'History (2)')
})

test('tableSheet: a logo Excel cannot show is replaced by the company name', () => {
  const wb = new ExcelJS.Workbook()
  const ws = xlsx.tableSheet(wb, acmeKit, { name: 'S', title: 'T', logoBytes: SVG, columns: [{ header: 'A', width: 10 }], rows: [] })
  assert.equal(ws.getImages().length, 0)
  assert.equal(ws.getCell(1, 1).value, acmeKit.tenant.displayName)
})

test('spreadsheet stripes are lightened like Word when ice is too dark', () => {
  const kit = { ...acmeKit, palette: { ...acmeKit.palette, ice: '404040' } }
  assert.equal(xlsx.xlsxTheme(kit).zebraFill.fgColor.argb, `FF${docx.softFill(kit)}`)
})

test('photoGrid: bytes from another JavaScript realm are read, not thrown on', async () => {
  const bytes = runInNewContext('new Uint8Array(source)', { source: [...png(900, 1200)] })
  assert.equal(bytes instanceof Uint8Array, false)
  assert.doesNotThrow(() => docx.photoGrid(acmeKit, { photos: [{ bytes, mime: 'image/png' }] }))
})
