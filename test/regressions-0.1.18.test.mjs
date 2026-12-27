// One test per fault fixed in v0.1.18. Each fails against v0.1.17.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import JSZip from 'jszip'
import { docx } from '../dist/documents.esm.js'
import { acmeKit } from './fixtures.mjs'

async function parts(children, opts = {}) {
  const zip = await JSZip.loadAsync(await docx.toBuffer(docx.createDocument(acmeKit, { sections: [{ children }], ...opts })))
  const read = (p) => zip.file(p).async('string')
  return { body: await read('word/document.xml'), styles: await read('word/styles.xml'), core: await read('docProps/core.xml') }
}
const grid = (xml) => [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]))

test('kvTable: the label column takes the share asked for, in a fixed layout', async () => {
  for (const pct of [30, 45]) {
    const { body } = await parts([docx.kvTable(acmeKit, [['Date', '1 July 2026']], pct)])
    const [label, value] = grid(body)
    assert.equal(Math.round((label / (label + value)) * 100), pct)
    assert.match(body, /<w:tblLayout w:type="fixed"\/>/)
  }
})

test('kvTable is as wide as dataTable', async () => {
  const total = async (table) => grid((await parts([table])).body).reduce((a, b) => a + b, 0)
  assert.equal(
    await total(docx.kvTable(acmeKit, [['Date', '1 July 2026']])),
    await total(docx.dataTable(acmeKit, { head: ['A', 'B'], widths: [30, 70], rows: [['1', '2']] })),
  )
})

test('the document says it is in Australian English', async () => {
  const { styles } = await parts([docx.body('Colour')])
  assert.match(styles, /<w:docDefaults>.*<w:lang w:val="en-AU"\/>.*<\/w:docDefaults>/s)
})

test('last modified by names the creator, not "Un-named"', async () => {
  const by = (core) => core.match(/<cp:lastModifiedBy>(.*?)<\/cp:lastModifiedBy>/)[1]
  assert.equal(by((await parts([docx.body('x')])).core), acmeKit.tenant.displayName)
  assert.equal(by((await parts([docx.body('x')], { creator: 'A. Person' })).core), 'A. Person')
})

const PNG_1PX = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
// The same pixel declared 4:3, the shape of the default box: the size is read from the header.
const PNG_4x3 = Buffer.from(PNG_1PX)
PNG_4x3.writeUInt32BE(4, 16)
PNG_4x3.writeUInt32BE(3, 20)
const photos = Array(3).fill({ bytes: PNG_4x3, mime: 'image/png' })
const shares = (xml) => {
  const g = grid(xml)
  const total = g.reduce((a, b) => a + b, 0)
  return g.map((w) => Math.round((w / total) * 100))
}

test('masthead: the title gets 68% of the width, the logo 32%', async () => {
  assert.deepEqual(shares((await parts([docx.masthead(acmeKit, { title: 'T' })])).body), [68, 32])
})

test('tiles, signatures and photos: columns are equal and fixed, whatever is in them', async () => {
  const long = 'A very long caption that would otherwise push its own column wider'
  for (const [table, want] of [
    [docx.kpiRow(acmeKit, [{ label: long, value: '1' }, { label: 'B', value: '2' }, { label: 'C', value: '3' }, { label: 'D', value: '4' }]), [25, 25, 25, 25]],
    [docx.signatureGrid(acmeKit, { attendees: [{ name: long }, { name: 'B' }] }), [50, 50]],
    [docx.photoGrid(acmeKit, { photos }), [50, 50]],
  ]) {
    const { body } = await parts([table])
    assert.deepEqual(shares(body), want)
    assert.match(body, /<w:tblLayout w:type="fixed"\/>/)
  }
})

test('photoGrid: a photo never outgrows its column, and keeps its shape', async () => {
  const size = async (columns) => {
    const { body } = await parts([docx.photoGrid(acmeKit, { photos, columns })])
    const [, w, h] = body.match(/<wp:extent cx="(\d+)" cy="(\d+)"/).map(Number)
    return { w: w / 9525, h: h / 9525 } // EMU to px
  }
  assert.deepEqual(await size(2), { w: 288, h: 216 }) // the default two-up size is unchanged
  const three = await size(3)
  assert.ok(three.w < 642 / 3, `${three.w}px fits a third of the page`)
  assert.ok(Math.abs(three.w / three.h - 288 / 216) < 0.02)
})
